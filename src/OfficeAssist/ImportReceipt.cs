using System.Runtime.InteropServices;

namespace OfficeAssist;

// 直近の書き込み先だけを保持する。Excelの参照やファイルを開けるパスはUIへ渡さない。
internal sealed record ImportLocation(ExcelConnection.ObservedWindow Window, string BookId, string Book, string Sheet, string Address)
{
    public override string ToString() => $"{Book} ｜ {Sheet} ｜ {Address}";

    internal static ImportLocation Capture(ComScope com, dynamic sheet, string address)
    {
        dynamic book = com.Own(sheet.Parent);
        dynamic window = ExcelTargetEditor.VisibleWindows(com, (object)book).First();
        nint root = Native.GetAncestor((nint)(int)window.Hwnd, 2);
        // 取り込み中は対象がモーダルロック中でも識別子を取得する。
        uint thread = Native.GetWindowThreadProcessId(root, out uint pid);
        return new(new(root, thread, pid), (string)book.FullName, (string)book.Name, (string)sheet.Name, address);
    }

    internal bool Matches(nint root, string bookId, string sheetName) =>
        root == Window.Root && bookId == BookId && sheetName == Sheet;

    [DllImport("user32.dll")] static extern bool SetForegroundWindow(nint hwnd);
    internal bool TryGoTo()
    {
        try
        {
            var (root, handle) = ExcelConnection.DropTarget(Window);
            if (handle == 0) return false;
            using var com = new ComScope();
            dynamic window = ExcelConnection.Attach(com, handle);
            dynamic book = com.Own(com.Own(window.ActiveSheet).Parent);
            if ((string)book.FullName != BookId) return false;
            dynamic sheet = ExcelImportEngine.ResolveSheet(com, book, Sheet);
            if (!Matches(Native.GetAncestor((nint)(int)window.Hwnd, 2), (string)book.FullName, (string)sheet.Name)
                || (int)sheet.Visible != -1 || !Window.IsCurrent) return false;
            dynamic range = com.Own(sheet.Range[Address]);
            window.Activate();
            com.Own(window.Application).Goto(range, true);
            SetForegroundWindow(root);
            return true;
        }
        catch (Exception) { return false; }
    }
}

internal static class ImportReceipt
{
    internal static string Summary(int inputCount, IReadOnlyList<ExcelImportEngine.Write> writes, bool append)
    {
        long rows = writes.Sum(w => (long)w.Table.RowCount - (w.Header ? 1 : 0));
        string action = append ? "追記" : "取り込み";
        return $"{action}完了　入力{inputCount}ファイル → {writes.Count}表・{rows:N0}データ行";
    }

    internal static ExcelPictureInserter.Result Tables(ComScope com, IReadOnlyList<ExcelImportEngine.Write> writes,
        TabularImportOptions options, string? warning = null)
    {
        var summary = Summary(options.SourceCount ?? writes.Count, writes, options.Destination == ImportDestination.AppendSameSheet);
        var locations = new List<ImportLocation>();
        foreach (var write in writes)
        {
            try
            {
                string address = ExcelAddress.Output(write.Row, write.Column, write.Table.RowCount, write.Table.ColumnCount);
                locations.Add(ImportLocation.Capture(com, write.Sheet, address));
            }
            catch (Exception) { /* 書き込み済みの表をリンク取得失敗で取り消さない。 */ }
        }
        return new(summary, warning, locations);
    }
}
