namespace OfficeAssist;

internal sealed class PreviewValidationForm : BrandedForm
{
    internal readonly record struct Position(int File, int Row, int Column);
    internal Position? SelectedPosition => selected;
    Position? selected;
    internal PreviewValidationForm(ImportPreviewValidation? validation, IEnumerable<ExcelPreviewCell>? displayErrors, string? failure, int previewFile = 0)
    {
        Text = WindowTitle.Create("取り込み前の検証結果"); ClientSize = new(1040, 540); MinimumSize = new(700, 350); MinimizeBox = false; TopMost = true; ShowInTaskbar = false;
        var grid = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
            AllowUserToOrderColumns = false, AutoGenerateColumns = false, RowHeadersVisible = false };
        foreach (var item in new[] { ("元の位置", 320), ("列", 60), ("元の値", 230), ("理由", 500) })
            grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = item.Item1, Width = item.Item2, SortMode = DataGridViewColumnSortMode.NotSortable });
        grid.MultiSelect = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        void Add(Position position, string origin, string raw, string reason)
        {
            int index = grid.Rows.Add(origin, position.Column + 1, raw, reason);
            grid.Rows[index].Tag = position;
            grid.Rows[index].Cells[0].ToolTipText = "Enter またはダブルクリックで該当列へ移動";
        }
        if (validation is not null) foreach (var error in validation.Examples)
            Add(new(error.File, error.Row, error.Column), error.Origin, error.Raw, error.Reason);
        if (displayErrors is not null) foreach (var error in displayErrors.Take(200))
            Add(new(previewFile, error.Row, error.Column), $"プレビュー行{error.Row + 1}", error.Raw, error.Error ?? "");
        void Choose(int row)
        {
            if (row < 0 || grid.Rows[row].Tag is not Position position) return;
            selected = position;
            DialogResult = DialogResult.OK;
        }
        grid.CellDoubleClick += (_, e) => Choose(e.RowIndex);
        grid.KeyDown += (_, e) =>
        {
            if (e.KeyData != Keys.Enter) return;
            e.SuppressKeyPress = true;
            Choose(grid.CurrentCell?.RowIndex ?? -1);
        };
        if (failure is not null && grid.Rows.Count == 0) grid.Rows.Add("", "", "", failure);
        var summary = new Label { Dock = DockStyle.Top, Height = 32, Text = validation is null ? "全件の変換検査を実行中" : $"検査 {validation.Cells}セル / 変換エラー {validation.ErrorCount}件（先頭200件まで表示）" };
        var close = new Button { Text = "閉じる", Dock = DockStyle.Bottom, DialogResult = DialogResult.OK, Height = 34 }; Controls.Add(grid); Controls.Add(summary); Controls.Add(close); CancelButton = close;
    }
}
