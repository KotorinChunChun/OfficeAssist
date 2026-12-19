using OfficeAssist;

internal static partial class Program
{
    static void ErrorNavigationTests()
    {
        var first = new TabularData("先頭.csv", [["ID"], ["01"]]);
        var source = new TabularData("明細.tsv", Enumerable.Range(0, 15).Select(i =>
            Enumerable.Range(0, 12).Select(c => i == 0 ? "列" + c : i == 13 && c == 11 ? "abc" : "42").ToArray()).ToArray());
        using var firstRows = first.Rows;
        using var sourceRows = source.Rows;
        var types = Enumerable.Repeat(ColumnType.Number, 12).ToArray();
        var validation = ImportPreviewValidation.Check([first, source],
            new(ImportDestination.Selection, [[ColumnType.TextFormat], types], true), default);
        using var errors = new PreviewValidationForm(validation, [], null);
        var grid = errors.Controls.OfType<DataGridView>().Single();
        _ = errors.Handle; _ = grid.Handle;
        grid.CurrentCell = grid[0, 0];
        var key = new KeyEventArgs(Keys.Enter);
        typeof(Control).GetMethod("OnKeyDown", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!.Invoke(grid, [key]);
        var target = new PreviewValidationForm.Position(1, 13, 11);
        Check(key.SuppressKeyPress && errors.SelectedPosition == target, "Enterで表示文字列を解析せずにファイル・行・列を取得");
        using var show = new PreviewValidationForm(null, [new(7, 2, "a", "", null, "", "", "", "失敗")], null, 1);
        var display = show.Controls.OfType<DataGridView>().Single();
        typeof(DataGridView).GetMethod("OnCellDoubleClick", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!
            .Invoke(display, [new DataGridViewCellEventArgs(0, 0)]);
        Check(show.SelectedPosition == new PreviewValidationForm.Position(1, 7, 2), "ダブルクリックで表示エラーの位置を取得");

        using var form = new TabularImportForm([first, source], formatPreview: new ScrollPreview(), defaults: new TabularDropProfile(Header: true));
        _ = form.Handle;
        var preview = (DataGridView)form.Controls.Find("ImportDataPreview", true).Single();
        _ = preview.Handle;
        var mode = (ComboBox)form.Controls.Find("PreviewMode", true).Single();
        var file = (ComboBox)form.Controls.Find("ImportFile", true).Single();
        var status = form.Controls.Find("ImportStatus", true).Single();
        PumpUntil(() => form.IsReady, "初期検証");
        foreach (int value in new[] { 1, 0, 2 })
        {
            mode.SelectedIndex = value;
            form.GoToError(target);
            Check(file.SelectedIndex == 1 && preview.CurrentCell?.ColumnIndex == 11 && mode.SelectedIndex == value
                && (value == 2 ? preview.RowCount > 10 : preview.RowCount == 1), $"表示設定{value}を保持して別ファイルの画面外の列へ移動");
            var type = (ComboBox)form.Controls.Find("ColumnType11", true).Single();
            type.SelectedIndex = (int)ColumnType.Number;
            PumpUntil(() => form.IsReady && status.Text.Contains("変換エラー 1件"), "数値列のエラーを検出");
            type.SelectedIndex = (int)ColumnType.TextFormat;
            PumpUntil(() => form.IsReady && form.IsFormattingReady, "列形式の訂正を反映");
            Check(!status.Text.Contains("変換エラー"), "文字列に戻すと再検証でエラーが解消");
        }
        var merged = TabularTransform.Prepare([first, source], new(Merge: true), true).Tables;
        var options = TabularImportOptions.Infer(merged, header: true);
        options.Types[0][12] = ColumnType.Number;
        var problem = ImportPreviewValidation.Check(merged, options, default).Examples.Single();
        using var combined = new TabularImportForm(merged);
        _ = combined.Handle;
        combined.GoToError(new(problem.File, problem.Row, problem.Column));
        var combinedGrid = (DataGridView)combined.Controls.Find("ImportDataPreview", true).Single();
        Check(problem.Origin.Contains("明細.tsv") && combinedGrid.CurrentCell?.ColumnIndex == 12
            && Convert.ToString(combinedGrid.CurrentCell.Value) == "abc", "結合で追加されたファイル名列を含めて該当値を表示");
    }
}
