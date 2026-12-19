using OfficeAssist;

internal static partial class Program
{
    static void ImportUxTests()
    {
        Check(ExcelAddress.Output(3, 2, 150, 5) == "B3:F152", "開始位置と出力幅・高さから予定範囲を計算");
        Check(ExcelAddress.Output(1048576, 16384, 1, 1) == "XFD1048576", "Excelの最終セルを絶対参照記号なしで表示");
        Check(ExcelAddress.Output(7, 26, 2, 2) == "Z7:AA8", "列名の繰り上がり");
        Reject(() => ExcelAddress.Output(1048576, 1, 2, 1), "行上限を超える範囲を拒否");
        Reject(() => ExcelAddress.Output(1, 16384, 1, 2), "列上限を超える範囲を拒否");
        ErrorNavigationTests();
        var table = new TabularData("a.csv", [["ID", "項目"], ["01", "a"]]);
        using var rows = table.Rows;
        var options = TabularImportOptions.Infer([table]) with { Destination = ImportDestination.NewBook };
        Check(ExcelPreviewContext.PlannedRange(new object(), [table], options, 0) == "A1:B2", "新規ブックは見出しを含む範囲");
        var write = new ExcelImportEngine.Write(table, options.Types[0], [0, 0], new object(), 3, 2, true);
        var summary = ImportReceipt.Summary(3, [write], false);
        Check(summary.Contains("入力3ファイル → 1表・1データ行"), "結合前のファイル数と見出しを除く出力行数");
        Check(ImportReceipt.Summary(2, [write, write with { Header = false }], true).Contains("2表・3データ行"), "追記で見出しを二重に引かない");
        using var scope = new ComScope();
        Check(ImportReceipt.Tables(scope, [write], options).Locations?.Count == 0, "移動先を取得できなくても成功結果を返す");
        var location = new ImportLocation(new(0, 0, 0), "book", "book", "sheet", "B3:C4");
        Check(!location.TryGoTo() && !location.Matches(1, "book", "sheet") && !location.Matches(0, "other", "sheet")
            && !location.Matches(0, "book", "other"), "終了済みのExcel・異なるウィンドウやブック・シートへの移動を拒否");
        using var main = new MainForm();
        main.SetImport(new(summary, null, [location, location with { Sheet = "sheet2" }]));
        main.SetResult("設定を保存しました。");
        var targets = (ComboBox)main.Controls.Find("ImportLocations", true).Single();
        Check(main.Controls.Find("LastImport", true).Single().Text == summary && targets.Items.Count == 2, "設定保存後も結果と移動先を保持");
        main.SetImport(new("次の取り込み", null, [location]));
        Check(targets.Items.Count == 1 && Equals(targets.SelectedItem, location), "直近の取り込みだけを保持");
        using var picture = new InsertOptionsForm("A1:B3,D1:E3", 3, areaCount: 2);
        var group = picture.Controls.OfType<TableLayoutPanel>().Single().Controls.OfType<GroupBox>().First();
        Check(group.Text.Contains("最後の範囲に2枚"), "画像3枚を2範囲に配置する前に重なりを明示");
        group.Controls[0].Controls.OfType<RadioButton>().First().Checked = true;
        Check(group.Text.Contains("最後の範囲に3枚"), "ドロップ位置に切り替えると枚数を更新");
    }
}
