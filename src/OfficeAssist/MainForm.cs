namespace OfficeAssist;

internal sealed class MainForm : BrandedForm
{
    readonly CheckBox enabled = new() { Text = "Excelへのファイルドロップ・貼り付け", Checked = true, AutoSize = true };
    readonly Label result = new() { Text = "待機中", AutoSize = false, Dock = DockStyle.Fill };
    readonly Label dropArea = new() { Name = "FileDropArea", Text = "画像・CSV・TSVをここにドロップ", TextAlign = ContentAlignment.MiddleCenter,
        Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle };
    readonly ToolTip tips = new();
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
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(20), RowCount = 3, ColumnCount = 1 };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.Controls.Add(enabled, 0, 0);
        layout.Controls.Add(dropArea, 0, 1);
        layout.Controls.Add(result, 0, 2);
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

    public void SetResult(string message) => result.Text = message;
    protected override void Dispose(bool disposing)
    {
        if (disposing) tips.Dispose();
        base.Dispose(disposing);
    }
}
