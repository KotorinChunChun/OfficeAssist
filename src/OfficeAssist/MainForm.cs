namespace OfficeAssist;

internal sealed class MainForm : BrandedForm
{
    readonly CheckBox enabled = new() { Text = "Excelへのファイルドロップ・貼り付け", Checked = true, AutoSize = true };
    readonly Label result = new() { Text = "待機中", AutoSize = false, Dock = DockStyle.Fill };
    readonly Label dropArea = new() { Name = "FileDropArea", Text = "画像・CSV・TSVをここにドロップ", TextAlign = ContentAlignment.MiddleCenter,
        Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle };
    readonly ToolTip tips = new();
    readonly LinkLabel lastImport = new() { Name = "LastImport", Visible = false, Dock = DockStyle.Top, Height = 28, UseMnemonic = false, AutoEllipsis = true };
    readonly ComboBox locations = new() { Name = "ImportLocations", DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Top, Visible = false };
    public event Action<bool>? FeatureChanged;
    internal event Func<string[], int, bool>? FilesDropped;
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    internal bool FeatureEnabled { get => enabled.Checked; set => enabled.Checked = value; }
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    internal bool AllowExit { get; set; }

    public MainForm()
    {
        Text = WindowTitle.Create();
        StartPosition = FormStartPosition.CenterScreen;
        MinimizeBox = false;
        MaximizeBox = false;
        TopMost = true;
        ClientSize = new Size(440, 210);
        MinimumSize = new Size(400, 220);
        Font = new Font("Yu Gothic UI", 10);
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(20), RowCount = 5, ColumnCount = 1 };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.Controls.Add(enabled, 0, 0);
        layout.Controls.Add(dropArea, 0, 1);
        layout.Controls.Add(lastImport, 0, 2);
        layout.Controls.Add(locations, 0, 3);
        layout.Controls.Add(result, 0, 4);
        lastImport.LinkClicked += (_, _) =>
        {
            if (locations.SelectedItem is not ImportLocation location) return;
            if (location.TryGoTo()) Hide();
            else
            {
                SetResult("元のブックとシートが開いていて操作可能か確認してください。");
                if (!location.Window.IsCurrent) lastImport.Enabled = false;
            }
        };
        Controls.Add(layout);
        tips.SetToolTip(enabled, "画像を挿入し、CSV・TSVを選択セルから展開します。");
        tips.SetToolTip(result, "直近の操作結果です。ウィンドウの×ボタンでは通知領域に常駐します。");
        tips.SetToolTip(dropArea, "Excelで対象のブックとセルを選んでから、ここへファイルをドロップします。");
        EnableFileDrop(this);
        EnableFileDrop(dropArea);
        enabled.CheckedChanged += (_, _) => FeatureChanged?.Invoke(enabled.Checked);
        FormClosing += (_, e) =>
        {
            if (!AllowExit && e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; Hide(); }
        };
    }

    void EnableFileDrop(Control target)
    {
        target.AllowDrop = true;
        bool supported = false;
        target.DragEnter += (_, e) =>
        {
            supported = ExcelDropData.Read(e.Data, e.AllowedEffect) is not null;
            e.Effect = supported ? DragDropEffects.Copy : DragDropEffects.None;
            if (!supported) ReportUnsupportedDrop();
        };
        target.DragOver += (_, e) => e.Effect = supported ? e.AllowedEffect & DragDropEffects.Copy : DragDropEffects.None;
        target.DragLeave += (_, _) => supported = false;
        target.DragDrop += (_, e) =>
        {
            supported = false;
            e.Effect = DragDropEffects.None;
            if (ExcelDropData.Read(e.Data, e.AllowedEffect) is not { } files) ReportUnsupportedDrop();
            else if (FilesDropped?.Invoke(files, e.KeyState) == true) e.Effect = DragDropEffects.Copy;
        };
    }

    void ReportUnsupportedDrop() => SetResult("画像・CSV・TSV、またはCSV・TSVを含むフォルダーをドロップしてください。");

    internal void SetImport(ExcelPictureInserter.Result receipt)
    {
        locations.Items.Clear();
        if (receipt.Locations is { Count: > 0 } items)
        {
            locations.Items.AddRange(items.Cast<object>().ToArray());
            locations.SelectedIndex = 0;
        }
        locations.Visible = locations.Items.Count > 0;
        lastImport.Text = receipt.Message;
        lastImport.Visible = true;
        lastImport.Enabled = locations.Items.Count > 0;
        tips.SetToolTip(lastImport, lastImport.Enabled ? receipt.Message + "\n選択した範囲へ移動" : receipt.Message);
        int height = (int)(290 * DeviceDpi / 96f);
        if (ClientSize.Height < height) ClientSize = new(ClientSize.Width, height);
        SetResult(receipt.Warning ?? "");
    }

    public void SetResult(string message)
    {
        result.Text = message;
        tips.SetToolTip(result, message);
    }
    protected override void Dispose(bool disposing)
    {
        if (disposing) tips.Dispose();
        base.Dispose(disposing);
    }
}
