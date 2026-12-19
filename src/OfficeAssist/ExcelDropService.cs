namespace OfficeAssist;

internal sealed class ExcelDropService : IDisposable
{
    readonly System.Windows.Forms.Timer timer = new() { Interval = 15 };
    readonly DropOverlay overlay = new();
    readonly DropGesture gesture = new();
    readonly MousePressMonitor? mouse;
    readonly ClipboardFilePaste? clipboard;
    readonly Control dispatcher;
    readonly Action<string, bool> report;
    internal event Action<ExcelPictureInserter.Result>? Imported;
    readonly DropDiagnostics? diagnostics;
    bool externalSource, suppressed, sourceUnknown;
    DropPressSource pressInput;
    volatile bool enabled = true, busy, disposed;
    int dragPollQueued, dragAttempt;
    bool allowLinkedImages;
    Point origin;
    nint target;
    ExcelConnection.ObservedWindow? lastExcel;
    internal bool Busy { get => busy; private set => busy = value; }
    internal bool Enabled
    {
        get => enabled;
        set
        {
            enabled = value;
            if (!value) { suppressed = true; overlay.Reset(); clipboard?.Reset(); }
        }
    }

    internal ExcelDropService(Control dispatcher, Action<string, bool> report, bool startTimer = true)
    {
        this.dispatcher = dispatcher;
        this.report = report;
        _ = overlay.Handle;
        overlay.Rejected += () => { suppressed = true; overlay.Reset(); };
        overlay.Progress += stage => Trace(dragAttempt, stage);
        overlay.FilesDropped += QueueInsert;
        timer.Tick += (_, _) => Tick();
        if (startTimer)
        {
            clipboard = new ClipboardFilePaste();
            diagnostics = new DropDiagnostics(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OfficeAssist", "drop-diagnostics.log"));
            mouse = new MousePressMonitor(gesture, keys => enabled && !Busy && clipboard.TryQueue(keys), QueueDragPoll);
            timer.Start();
        }
    }

    void Tick()
    {
        bool down = (Native.GetAsyncKeyState(1) & 0x8000) != 0;
        RememberForegroundExcel();
        PollDrag(down);
        if (enabled && !Busy && clipboard is not null)
        {
            if (clipboard.Take() is { } paste)
            {
                int attempt = StartAttempt(DropStage.ClipboardPaste);
                if (Native.FocusedExcelSheet() == paste.Sheet)
                    QueueFiles(paste.Files, Native.GetAncestor(paste.Sheet, 2), null, paste.Sheet, paste.KeyState, false, attempt: attempt);
                else
                {
                    Trace(attempt, DropStage.ExcelLost);
                    report("貼り付け先のExcelを確認できません。対象のセルを選んで、再度貼り付けてください。", true);
                }
            }
            // ドラッグ中は、クリップボードのOLE要求より先にドロップ先を追跡する。
            if (!Busy && !down) clipboard.Update();
        }
    }

    void QueueDragPoll()
    {
        if (!enabled || Busy || disposed || Interlocked.Exchange(ref dragPollQueued, 1) != 0) return;
        try
        {
            dispatcher.BeginInvoke(() =>
            {
                Interlocked.Exchange(ref dragPollQueued, 0);
                if (!disposed) PollDrag((Native.GetAsyncKeyState(1) & 0x8000) != 0);
            });
        }
        catch (InvalidOperationException) { Interlocked.Exchange(ref dragPollQueued, 0); }
    }

    void PollDrag(bool down)
    {
        if (!Native.GetCursorPos(out var point)) { overlay.Reset(); return; }
        if (gesture.TakePress(down, point, Native.WindowFromPoint) is { } press)
        {
            overlay.Reset();
            target = 0;
            dragAttempt = 0;
            origin = press.Position;
            externalSource = (down || press.Input == DropPressSource.RawInput) && Native.IsExternalImageDragSource(press.Source);
            pressInput = press.Input;
            sourceUnknown = down && pressInput == DropPressSource.PointerPoll && !externalSource;
            allowLinkedImages = externalSource && Native.IsExplorer(press.Source);
            suppressed = false;
        }
        bool moved = Math.Abs(point.X - origin.X) >= SystemInformation.DragSize.Width
            || Math.Abs(point.Y - origin.Y) >= SystemInformation.DragSize.Height;
        if (enabled && !Busy && down && sourceUnknown && moved && Native.ExcelRootAt(point) != 0)
        {
            sourceUnknown = false;
            Trace(StartAttempt(DropStage.MousePoll), DropStage.SourceUnknown);
        }
        if (!suppressed && (Native.GetAsyncKeyState(27) & 0x8000) != 0)
        {
            suppressed = true;
            Trace(dragAttempt, DropStage.Escape);
        }
        if (!enabled || Busy || !externalSource || suppressed)
        { overlay.Reset(); return; }
        if (!down)
        {
            if (!gesture.WaitForDrop(Environment.TickCount64, overlay.Receiving, overlay.Visible))
            {
                Trace(dragAttempt, DropStage.NoOleDrop);
                overlay.Reset(); externalSource = false;
            }
            return;
        }
        if (!moved) return;
        if (overlay.Visible)
        {
            if (Native.IsUsableExcelRoot(target) && overlay.Bounds.Contains(point)) return;
            overlay.Reset();
        }
        target = Native.ExcelRootAt(point);
        if (target == 0 || !Native.GetWindowRect(target, out var rect)) return;
        if (dragAttempt == 0) dragAttempt = StartAttempt(pressInput switch
        {
            DropPressSource.RawInput => DropStage.MouseRawInput,
            DropPressSource.Hook => DropStage.MouseHook,
            _ => DropStage.MousePoll
        });
        Trace(dragAttempt, DropStage.ExcelDetected);
        overlay.ImageBounds = Native.VisibleExcelSheet(target, point).Bounds;
        overlay.Bounds = rect.Bounds;
        overlay.Show();
    }

    bool QueueInsert(string[] files, Point point, int keyState)
    {
        if (Busy || !enabled || gesture.HasPendingPress)
        {
            Trace(dragAttempt, Busy ? DropStage.Busy : !enabled ? DropStage.Paused : DropStage.Cancelled);
            return false;
        }
        suppressed = true;
        return QueueFiles(files, target, point, 0, keyState, allowLinkedImages, attempt: dragAttempt);
    }

    internal bool QueueFormDrop(string[] files, int keyState)
    {
        int attempt = StartAttempt(DropStage.FormDrop);
        if (!Enabled || Busy)
        {
            Trace(attempt, Busy ? DropStage.Busy : DropStage.Paused);
            report(!Enabled ? "受付を一時停止しています。チェックを入れてからドロップしてください。"
                : "別のファイルを処理中です。完了後にもう一度ドロップしてください。", true);
            return false;
        }
        RememberForegroundExcel();
        var (root, sheet) = ExcelConnection.DropTarget(lastExcel);
        if (sheet == 0)
        {
            Trace(attempt, DropStage.NoExcel);
            report("Excelで取り込み先のブックとセルを選んでから、もう一度ドロップしてください。", true);
            return false;
        }
        return QueueFiles(files, root, null, sheet, keyState, false, viaForm: true, attempt: attempt);
    }

    void RememberForegroundExcel()
    {
        nint foreground = Native.GetForegroundWindow();
        if (lastExcel is { } previous && foreground == previous.Root && previous.IsCurrent) return;
        if (ExcelConnection.Observe(foreground) is { } observed) lastExcel = observed;
    }

    bool QueueFiles(string[] files, nint handle, Point? point, nint pastedSheet, int keyState, bool allowLinks, bool viaForm = false, int attempt = 0)
    {
        var reviewedWindow = viaForm ? ExcelConnection.Observe(handle) : null;
        ReceivedImageBatch? batch = null;
        ReceivedTabularBatch? tables = null;
        bool showOptions = false;
        try
        {
            bool tabular = TabularInputDiscovery.Accepts(files);
            showOptions = viaForm || InsertSettings.LoadBehavior().Show(tabular, keyState);
            if (tabular) tables = ReceivedTabularBatch.Capture(files);
            else batch = ReceivedImageBatch.Capture(files);
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or ArgumentException
            or InvalidOperationException or System.Runtime.InteropServices.ExternalException)
        { Trace(attempt, DropStage.CaptureFailed); report("ファイルを受け取れませんでした: " + ex.Message, true); return false; }
        Busy = true;
        Trace(attempt, DropStage.Accepted);
        if (viaForm) report($"{files.Length}件のファイルを受け付けました。", false);
        // OLEのDrop呼出中にExcelへCOMを送るとビジーになるため、応答後にUIキューから実行する。
        try { dispatcher.BeginInvoke(new Action(() =>
        {
            using var received = batch;
            using var receivedTables = tables;
            try
            {
                bool targetValid = viaForm
                    ? reviewedWindow is { IsCurrent: true } && Native.IsUsableExcelRoot(handle) && Native.IsWindowVisible(pastedSheet) && Native.GetAncestor(pastedSheet, 2) == handle
                    : point is { } position ? Native.ExcelRootAt(position) == handle : Native.FocusedExcelSheet() == pastedSheet;
                if (!targetValid)
                {
                    Trace(attempt, DropStage.ExcelLost);
                    report(!viaForm && !point.HasValue ? "貼り付け先のExcelを確認できません。対象のセルを選んで、再度貼り付けてください。"
                        : "取り込み先のExcelを確認できません。対象のブックとセルを選んで、再度ドロップしてください。", true);
                    return;
                }
                (nint Handle, Rectangle Bounds) sheet = point is { } drop ? Native.VisibleExcelSheet(handle, drop) : (pastedSheet, Rectangle.Empty);
                if (tables is null && point is { } hovered && !sheet.Bounds.Contains(hovered))
                { Trace(attempt, DropStage.ExcelLost); return; }
                var result = tables is not null ? ExcelTabularInserter.Insert(handle, sheet, point, tables, showOptions)
                    : ExcelPictureInserter.InsertInteractive(sheet.Handle, point, received!.Images, received.Originals, allowLinks, showOptions);
                if (result is not null)
                {
                    Trace(attempt, DropStage.Completed);
                    if (Imported is not null) Imported(result);
                    else report(result.Warning is null ? result.Message : result.Message + Environment.NewLine + result.Warning, false);
                    if (result.Warning is not null && tables is null) ExcelModalLock.ShowMessage(handle, result.Warning, WindowTitle.Create("ファイルの展開"), MessageBoxIcon.Warning);
                }
                else
                {
                    Trace(attempt, DropStage.Cancelled);
                    if (viaForm) report("取り込みをキャンセルしました。", false);
                }
            }
            catch (Exception ex)
            {
                Trace(attempt, DropStage.Failed);
                var message = ex is System.Runtime.InteropServices.COMException
                    ? "Excelへ接続できません。セルの編集やダイアログを閉じ、通常権限のExcelでやり直してください。"
                    : ex.Message;
                report(message, true);
                ExcelModalLock.ShowMessage(handle, message, WindowTitle.Create("ファイルの展開"), MessageBoxIcon.Warning);
            }
            finally { Busy = false; }
        })); }
        catch (InvalidOperationException)
        {
            Trace(attempt, DropStage.Failed);
            batch?.Dispose(); tables?.Dispose(); Busy = false;
            if (viaForm) report("取り込みを開始できませんでした。もう一度ドロップしてください。", true);
            return false;
        }
        return true;
    }

    int StartAttempt(DropStage stage)
    {
        int attempt = diagnostics?.NewAttempt() ?? 0;
        Trace(attempt, stage);
        return attempt;
    }

    void Trace(int attempt, DropStage stage) => diagnostics?.Record(attempt, stage);

    public void Dispose() { disposed = true; timer.Stop(); timer.Dispose(); mouse?.Dispose(); overlay.Dispose(); }
}
