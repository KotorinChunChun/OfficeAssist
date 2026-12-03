using System.Diagnostics;
using OfficeAssist;

internal static partial class Program
{
    static void ExcelDropTargetTests()
    {
        var existing = Process.GetProcessesByName("EXCEL").Select(process => { using (process) return process.Id; }).ToHashSet();
        using var com = new ComScope();
        dynamic app = com.Own(Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application")!)!);
        Native.GetWindowThreadProcessId((nint)(int)app.Hwnd, out uint pid);
        if (existing.Contains((int)pid)) throw new InvalidOperationException("検証専用Excelを作成できませんでした。");
        try
        {
            app.DisplayAlerts = false;
            dynamic books = com.Own(app.Workbooks);
            dynamic first = com.Own(books.Add(-4167));
            dynamic firstWindow = com.Own(app.ActiveWindow);
            dynamic second = com.Own(books.Add(-4167));
            dynamic secondWindow = com.Own(app.ActiveWindow);
            app.Visible = true;
            var rootA = Native.GetAncestor((nint)(int)firstWindow.Hwnd, 2);
            var rootB = Native.GetAncestor((nint)(int)secondWindow.Hwnd, 2);

            ExcelConnection.ObservedWindow? a = null;
            ExcelConnection.ObservedWindow? b = null;
            PumpUntil(() => (a = ExcelConnection.Observe(rootA)).HasValue && (b = ExcelConnection.Observe(rootB)).HasValue,
                "検証用の2ブックが表示される");
            Check(rootA != rootB && ExcelConnection.DropTarget(null) == default, "対象が未選択のまま複数ブックを開いていても受付先を推測しない");
            Verify(a, (string)first.FullName);
            Verify(b, (string)second.FullName);

            using (var blocked = new ExcelModalLock(rootA))
                Check(ExcelConnection.DropTarget(a) == default, "選択したブックが操作できないときは別ブックへ切り替えない");
            Verify(a, (string)first.FullName);
            first.Close(false);
            Check(ExcelConnection.DropTarget(a) == default, "前の対象を閉じても別ブックへ自動で振り替えない");
            Verify(b, (string)second.FullName);
            second.Close(false);
        }
        finally { app.Quit(); }

        void Verify(ExcelConnection.ObservedWindow? recorded, string expected)
        {
            var (root, sheet) = ExcelConnection.DropTarget(recorded);
            Check(root == recorded?.Root && sheet != 0 && Native.GetAncestor(sheet, 2) == root, "指定したExcelのルートとワークシートを選ぶ");
            dynamic selected = ExcelConnection.Attach(com, sheet);
            dynamic activeSheet = com.Own(selected.ActiveSheet), book = com.Own(activeSheet.Parent);
            Check((string)book.FullName == expected, "選択したExcelウィンドウを実ブックまで照合する");
        }
    }
}
