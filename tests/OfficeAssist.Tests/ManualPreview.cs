using OfficeAssist;

internal static partial class Program
{
    // README撮影用。常駐サービス・利用者設定・実Excelへ接続しない。
    static int ManualPreview(string[] args, string output)
    {
        int index = Array.IndexOf(args, "--manual-preview");
        string scene = index + 1 < args.Length ? args[index + 1] : "";
        using Form form = scene switch
        {
            "main" => new MainForm { AllowExit = true },
            "settings" => new InsertOptionsForm("", 0, settingsMode: true),
            "image" => new InsertOptionsForm("C5:F12", 2),
            "table" => new TabularImportForm([new TabularData("売上サンプル.csv", [
                ["商品", "数量", "単価"], ["色紙", "3", "120"], ["木の輪", "1", "350"], ["ひも", "2", "80"]])]),
            "table-wide" or "table-wide-scroll" => WideTablePreview(output),
            _ => throw new ArgumentException("場面はmain/settings/image/table/table-wide/table-wide-scrollを指定してください。")
        };
        if (scene == "table-wide-scroll") ArrangePreviewScroll(form, output);
        form.ShowInTaskbar = true;
        form.ShowDialog();
        File.WriteAllText(Path.Combine(output, "preview-" + scene + ".txt"), "利用者設定・Excelへの保存なしで終了");
        return 0;
    }

    static Form WideTablePreview(string output)
    {
        var tables = TabularFiles.Read([Path.Combine(output, "files", "02-wide-64cols.tsv")]);
        var form = new TabularImportForm(tables, formatPreview: new ExcelFormatPreview(),
            defaults: new TabularDropProfile(Destination: ImportDestination.NewBook, Header: true, Preview: PreviewMode.All));
        form.Disposed += (_, _) => { foreach (var table in tables) table.Rows.Dispose(); };
        return form;
    }

    static void ArrangePreviewScroll(Form form, string output)
    {
        form.Text = WindowTitle.Create("TSVスクロール検証");
        var work = Screen.PrimaryScreen!.WorkingArea;
        form.StartPosition = FormStartPosition.Manual;
        form.Location = new Point(work.Right - form.Width, work.Top + 24);
        var grid = (DataGridView)form.Controls.Find("ImportDataPreview", true).Single();
        var timer = new System.Windows.Forms.Timer { Interval = 75 };
        var start = Path.Combine(output, "scroll-start");
        int step = 0;
        timer.Tick += (_, _) =>
        {
            if (!File.Exists(start)) return;
            if (step < 180)
            {
                int row = step switch { < 20 => 0, < 60 => (step - 19) * 6, < 75 => 240,
                    < 115 => 240 - (step - 74) * 6, < 135 => 0, _ => 1250 };
                if (grid.FirstDisplayedScrollingRowIndex != row) grid.FirstDisplayedScrollingRowIndex = row;
                step++;
            }
            else if (step++ == 180)
            {
                File.WriteAllText(Path.Combine(output, "scroll-finished"), $"180ステップ / 最終表示行 {grid.FirstDisplayedScrollingRowIndex + 1}");
            }
            else if (step > 215)
            {
                timer.Stop();
                form.Close();
            }
        };
        form.Shown += (_, _) => timer.Start();
        form.Disposed += (_, _) => timer.Dispose();
    }
}
