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
    bool externalSource, suppressed;
    volatile bool enabled = true, busy;
    bool allowLinkedImages;
    Point origin;
    nint target, lastExcel;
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
        overlay.FilesDropped += QueueInsert;
        timer.Tick += (_, _) => Tick();
        if (startTimer)
        {
            clipboard = new ClipboardFilePaste();
            mouse = new MousePressMonitor(gesture, keys => enabled && !Busy && clipboard.TryQueue(keys));
            timer.Start();
        }
    }

    void Tick()
    {
        bool down = (Native.GetAsyncKeyState(1) & 0x8000) != 0;
        nint foreground = Native.GetForegroundWindow();
        if (foreground != lastExcel && Native.IsUsableExcelRoot(foreground)) lastExcel = foreground;
        if (enabled && !Busy && clipboard is not null)
        {
            if (clipboard.Take() is { } paste)
            {
                if (Native.FocusedExcelSheet() == paste.Sheet)
                    QueueFiles(paste.Files, Native.GetAncestor(paste.Sheet, 2), null, paste.Sheet, paste.KeyState, false);
                else report("貼り付け先のExcelを確認できません。対象のセルを選んで、再度貼り付けてください。", true);
            }
            // ドラッグ中は、クリップボードのOLE要求より先にドロップ先を追跡する。
            if (!Busy && !down) clipboard.Update();
        }
        if (!Native.GetCursorPos(out var point)) { overlay.Reset(); return; }
        if (gesture.TakePress(down, point, Native.WindowFromPoint) is { } press)
        {
            overlay.Reset();
            target = 0;
            origin = press.Position;
            externalSource = down && Native.IsExternalImageDragSource(press.Source);
            allowLinkedImages = externalSource && Native.IsExplorer(press.Source);
            suppressed = false;
        }
        if ((Native.GetAsyncKeyState(27) & 0x8000) != 0) suppressed = true;
        if (!enabled || Busy || !externalSource || suppressed)
        { overlay.Reset(); return; }
        if (!down)
        {
            if (!gesture.WaitForDrop(Environment.TickCount64, overlay.Receiving))
            { overlay.Reset(); externalSource = false; }
            return;
        }
        if (Math.Abs(point.X - origin.X) < SystemInformation.DragSize.Width
            && Math.Abs(point.Y - origin.Y) < SystemInformation.DragSize.Height) return;
        if (overlay.Visible)
        {
            if (!Native.IsWindow(target) || !Native.IsWindowVisible(target) || !overlay.Bounds.Contains(point)) overlay.Reset();
            return;
        }
        target = Native.ExcelRootAt(point);
        if (target == 0 || !Native.GetWindowRect(target, out var rect)) return;
        overlay.ImageBounds = Native.VisibleExcelSheet(target, point).Bounds;
        overlay.Bounds = rect.Bounds;
        overlay.Show();
    }

    bool QueueInsert(string[] files, Point point, int keyState)
    {
        if (Busy || !enabled || gesture.HasPendingPress) return false;
        suppressed = true;
        return QueueFiles(files, target, point, 0, keyState, allowLinkedImages);
    }

    internal bool QueueFormDrop(string[] files, int keyState)
    {
        if (!Enabled || Busy)
        {
            report(!Enabled ? "受付を一時停止しています。チェックを入れてからドロップしてください。"
                : "別のファイルを処理中です。完了後にもう一度ドロップしてください。", true);
            return false;
        }
        var (root, sheet) = ExcelConnection.DropTarget(lastExcel);
        if (sheet == 0)
        {
            report("Excelで取り込み先のブックとセルを選んでから、もう一度ドロップしてください。", true);
            return false;
        }
        return QueueFiles(files, root, null, sheet, keyState, false, viaForm: true);
    }

    bool QueueFiles(string[] files, nint handle, Point? point, nint pastedSheet, int keyState, bool allowLinks, bool viaForm = false)
    {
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
        { report("ファイルを受け取れませんでした: " + ex.Message, true); return false; }
        Busy = true;
        if (viaForm) report($"{files.Length}件のファイルを受け付けました。", false);
        // OLEのDrop呼出中にExcelへCOMを送るとビジーになるため、応答後にUIキューから実行する。
        try { dispatcher.BeginInvoke(new Action(() =>
        {
            using var received = batch;
            using var receivedTables = tables;
            try
            {
                bool targetValid = viaForm
                    ? Native.IsUsableExcelRoot(handle) && Native.IsWindowVisible(pastedSheet) && Native.GetAncestor(pastedSheet, 2) == handle
                    : point is { } position ? Native.ExcelRootAt(position) == handle : Native.FocusedExcelSheet() == pastedSheet;
                if (!targetValid)
                {
                    report(!viaForm && !point.HasValue ? "貼り付け先のExcelを確認できません。対象のセルを選んで、再度貼り付けてください。"
                        : "取り込み先のExcelを確認できません。対象のブックとセルを選んで、再度ドロップしてください。", true);
                    return;
                }
                (nint Handle, Rectangle Bounds) sheet = point is { } drop ? Native.VisibleExcelSheet(handle, drop) : (pastedSheet, Rectangle.Empty);
                if (tables is null && point is { } hovered && !sheet.Bounds.Contains(hovered)) return;
                var result = tables is not null ? ExcelTabularInserter.Insert(handle, sheet, point, tables, showOptions)
                    : ExcelPictureInserter.InsertInteractive(sheet.Handle, point, received!.Images, received.Originals, allowLinks, showOptions);
                if (result is not null)
                {
                    report(result.Warning is null ? result.Message : result.Message + Environment.NewLine + result.Warning, false);
                    if (result.Warning is not null && tables is null) ExcelModalLock.ShowMessage(handle, result.Warning, WindowTitle.Create("ファイルの展開"), MessageBoxIcon.Warning);
                }
                else if (viaForm) report("取り込みをキャンセルしました。", false);
            }
            catch (Exception ex)
            {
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
            batch?.Dispose(); tables?.Dispose(); Busy = false;
            if (viaForm) report("取り込みを開始できませんでした。もう一度ドロップしてください。", true);
            return false;
        }
        return true;
    }

    public void Dispose() { timer.Stop(); timer.Dispose(); mouse?.Dispose(); overlay.Dispose(); }
}
