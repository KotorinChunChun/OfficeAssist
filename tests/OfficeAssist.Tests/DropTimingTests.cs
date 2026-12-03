using System.Reflection;
using OfficeAssist;

internal static partial class Program
{
    static void DropTimingTests()
    {
        var gesture = new DropGesture();
        var explorer = new Point(10, 20);
        var excel = new Point(600, 400);
        static nint WindowAt(Point _) => 200;

        gesture.RecordPress(explorer, 100);
        Check(gesture.TakePress(true, excel, WindowAt) == new DropPress(explorer, 100),
            "タイマーの前にカーソルがExcelへ移動しても押下元を使う");
        gesture.RecordPress(explorer, 101);
        Check(gesture.HasPendingPress && gesture.TakePress(true, excel, WindowAt) == new DropPress(explorer, 101),
            "タイマーがボタン解放を取りこぼしても次の押下で受付を更新する");
        Check(!gesture.HasPendingPress && gesture.TakePress(true, excel, WindowAt) is null,
            "同じ押下を重複して処理しない");
        gesture.TakePress(false, excel, WindowAt);
        Check(gesture.WaitForDrop(100, true) && gesture.WaitForDrop(200, true) && !gesture.WaitForDrop(1100, true),
            "OLE受信中は解放後の遅い通知を待ち1秒で打ち切る");
        Check(gesture.TakePress(true, excel, WindowAt) == new DropPress(excel, 200, DropPressSource.PointerPoll), "押下通知が来ない場合もポーリングで受付を続ける");
        gesture.TakePress(false, excel, WindowAt);
        Check(gesture.WaitForDrop(2000, false) && !gesture.WaitForDrop(2045, false), "OLE受信前の待機は短時間で解除する");
        gesture.RecordPress(explorer, 100);
        gesture.TakePress(true, excel, WindowAt);
        gesture.TakePress(false, excel, WindowAt);
        Check(gesture.WaitForDrop(3010, false, overlayVisible: true) && gesture.WaitForDrop(3080, false, overlayVisible: true)
            && !gesture.WaitForDrop(3130, false, overlayVisible: true), "表示済みの受信面は遅れて届くOLE通知を120msまで待つ");
        gesture.RecordPress(explorer, 100, DropPressSource.RawInput);
        Check(gesture.TakePress(false, excel, WindowAt) == new DropPress(explorer, 100, DropPressSource.RawInput)
            && gesture.TakePress(true, excel, WindowAt) is null, "Raw Inputの押下がポーリングより先でも、押下元を取り直さない");
        gesture.RecordRelease();
        gesture.RecordPress(explorer, 101, DropPressSource.RawInput);
        Check(gesture.TakePress(true, excel, WindowAt) == new DropPress(explorer, 101, DropPressSource.RawInput),
            "離した瞬間をポーリングが取りこぼしても、次のドロップの押下元を保持する");
        gesture.RecordRelease();
        Check(gesture.TakePress(true, excel, WindowAt)?.Input == DropPressSource.PointerPoll,
            "解放通知の後で押下通知だけが欠けてもポーリングを再開する");
        Check(RawMouseInput.MessagePosition(0xFA60_0573) == new Point(1395, -1440), "負座標のモニターでも押下位置を符号付きで読む");

        using var overlay = new DropOverlay();
        int received = 0;
        var stages = new List<DropStage>();
        overlay.Progress += stages.Add;
        overlay.FilesDropped += (_, _, _) => { received++; return true; };
        var data = new DataObject(DataFormats.FileDrop, new[] { "fixture.csv" });
        var enter = typeof(Control).GetMethod("OnDragEnter", BindingFlags.NonPublic | BindingFlags.Instance)!;
        var drop = typeof(Control).GetMethod("OnDragDrop", BindingFlags.NonPublic | BindingFlags.Instance)!;
        DragEventArgs Event() => new(data, 0, 10, 20, DragDropEffects.Copy, DragDropEffects.None);
        enter.Invoke(overlay, [Event()]);
        Check(overlay.Receiving, "CSVのDragEnterで受信中になる");
        overlay.Reset();
        var stale = Event();
        drop.Invoke(overlay, [stale]);
        Check(!overlay.Receiving && received == 0 && stale.Effect == DragDropEffects.None, "中止したドラッグの遅いDropを受け付けない");
        enter.Invoke(overlay, [Event()]);
        var next = Event();
        drop.Invoke(overlay, [next]);
        Check(!overlay.Receiving && received == 1 && next.Effect == DragDropEffects.Copy, "中止の直後でも次のCSVを受け付ける");

        var leave = typeof(Control).GetMethod("OnDragLeave", BindingFlags.NonPublic | BindingFlags.Instance)!;
        enter.Invoke(overlay, [Event()]);
        leave.Invoke(overlay, [EventArgs.Empty]);
        Check(!overlay.Receiving, "DragLeaveは直前のデータを無効化する");
        enter.Invoke(overlay, [Event()]);
        drop.Invoke(overlay, [Event()]);
        Check(received == 2, "同じオーバーレイへの再入場で次のドロップを受け付ける");
        Check(stages.TakeLast(4).SequenceEqual(new[] { DropStage.OleEnter, DropStage.OleLeave, DropStage.OleEnter, DropStage.OleDrop }),
            "診断で同一ドラッグのOLE離脱・再入場・確定を区別する");

        using var main = new MainForm();
        var area = main.Controls.Find("FileDropArea", true).Single();
        string[]? dropped = null;
        main.FilesDropped += (files, _) => { dropped = files; return true; };
        var valid = new DragEventArgs(new DataObject(DataFormats.FileDrop, new[] { "first.csv", "second.tsv" }), 0, 20, 20, DragDropEffects.Copy, DragDropEffects.None);
        enter.Invoke(area, [valid]);
        Check(valid.Effect == DragDropEffects.Copy, "受付フォームの専用領域でCSV・TSVを受理する");
        drop.Invoke(area, [valid]);
        Check(valid.Effect == DragDropEffects.Copy && dropped?.SequenceEqual(new[] { "first.csv", "second.tsv" }) == true,
            "受付フォームで複数ファイルの順序を保ったまま処理へ渡す");
        var unsupported = new DragEventArgs(new DataObject(DataFormats.UnicodeText, "文字列"), 0, 20, 20, DragDropEffects.Copy, DragDropEffects.None);
        enter.Invoke(area, [unsupported]);
        Check(unsupported.Effect == DragDropEffects.None && ((Control)area.Parent!).Controls.OfType<Label>().Any(label => label.Text.Contains("フォルダーをドロップ")),
            "未対応データは受付フォームで理由が分かる");
        var image = new DragEventArgs(new DataObject(DataFormats.FileDrop, new[] { "image.png" }), 0, 20, 20, DragDropEffects.Copy, DragDropEffects.None);
        drop.Invoke(main, [image]);
        Check(image.Effect == DragDropEffects.Copy && dropped?.Single() == "image.png", "受付フォーム本体への画像ドロップも渡す");

        string message = "";
        using var service = new ExcelDropService(main, (text, _) => message = text, startTimer: false) { Enabled = false };
        Check(!service.QueueFormDrop(["first.csv"], 0) && message.Contains("一時停止"), "一時停止中も受付フォームは理由を表示する");
        var progress = new ImportProgress();
        Check(progress.ShouldRefresh(100) && !progress.ShouldRefresh(199) && progress.ShouldRefresh(200), "進捗表示は最初と100msごとに更新する");
    }

    static void DropDiagnosticsTests(string output)
    {
        string path = Path.Combine(output, "diagnostics-test.log");
        File.WriteAllText(path, new string('a', 65536));
        var diagnostics = new DropDiagnostics(path);
        int attempt = diagnostics.NewAttempt();
        diagnostics.Record(attempt, DropStage.MouseHook);
        diagnostics.Record(attempt, DropStage.ExcelDetected);
        diagnostics.Record(attempt, DropStage.NoOleDrop);
        diagnostics.FlushAsync().GetAwaiter().GetResult();
        var lines = File.ReadAllLines(path);
        Check(lines.Length == 3 && lines.Select(line => line.Split('\t')[^1]).SequenceEqual(new[] { "MouseHook", "ExcelDetected", "NoOleDrop" }),
            "同じ試行番号で押下・Excel到達・OLE未受信を順に保存する");
        Check(lines.All(line => line.Split('\t')[1] == $"{Environment.ProcessId}:{attempt}" && line.Split('\t').Length == 3)
            && new FileInfo(path + ".1").Length == 65536, "診断は日時・試行番号・段階だけを保存し、64KiBで前のログを切り替える");
    }
}
