using System.Diagnostics;
using OfficeAssist;

internal static partial class Program
{
    static void ReleaseUx(string output)
    {
        // 専用フォームの描画だけを採取する。デスクトップやExcel全体は撮影しない。
        void Capture(Form form, string name)
        {
            Application.DoEvents();
            using var image = new Bitmap(form.Width, form.Height);
            form.DrawToBitmap(image, new Rectangle(Point.Empty, image.Size));
            image.Save(Path.Combine(output, name + ".png"), System.Drawing.Imaging.ImageFormat.Png);
        }
        var existing = Process.GetProcessesByName("EXCEL").Select(p => { using (p) return p.Id; }).ToHashSet();
        using var com = new ComScope();
        dynamic app = com.Own(Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application")!)!);
        Native.GetWindowThreadProcessId((nint)(int)app.Hwnd, out uint pid);
        if (pid == 0 || existing.Contains((int)pid)) throw new InvalidOperationException("専用Excelを確認できません。");
        try
        {
            app.DisplayAlerts = false; app.EnableEvents = false;
            dynamic books = com.Own(app.Workbooks);
            dynamic book = com.Own(books.Add(-4167)), sheet = com.Own(book.ActiveSheet);
            dynamic window = com.Own(app.ActiveWindow);
            sheet.Name = "取込確認";
            app.Visible = true;
            com.Own(sheet.Range["B3,D10"]).Select();
            TabularData[] data = [new("商品.csv", [["番号","品名"],["001","鉛筆"],["002","ノート"]]),
                new("在庫.tsv", [["個数"],["18"]]), new("追加.csv", [["区分"],["A"]])];
            var options = TabularImportOptions.Infer(data, header: true);
            var targets = new ExcelTargetEditor(com, window);
            using (var form = new TabularImportForm(data, targets: targets, formatPreview: new ScrollPreview(), defaults: new(Header: true)))
            {
                form.Show();
                PumpUntil(() => form.IsReady, "取り込み準備");
                var planned = form.Controls.Find("PlannedRange", true).Single();
                Check(planned.Text == "→ B3:C5" && planned.Visible, "指定範囲の実画面表示");
                Capture(form, "plan");
                var file = (ComboBox)form.Controls.Find("ImportFile", true).Single();
                file.SelectedIndex = 2;
                Check(planned.Text == "→ D13:D14", "範囲不足分は最終表の下に1行空ける");
                file.SelectedIndex = 0;
                var type = (ComboBox)form.Controls.Find("ColumnType1", true).Single();
                type.SelectedIndex = (int)ColumnType.Number;
                PumpUntil(() => form.IsReady && !form.IsFormattingReady, "変換エラー");
                form.GoToError(new(0, 1, 1));
                var editor = (ComboBox)form.Controls.Find("ColumnType1", true).Single();
                Check(editor.Focused, "該当列の書式選択へフォーカス");
                editor.SelectedIndex = (int)ColumnType.TextFormat;
                PumpUntil(() => form.IsReady && form.IsFormattingReady, "変換エラー解消");
                form.Close();
            }
            ExcelPictureInserter.Result receipt = ExcelTabularInserter.Import(com, app, window, data, options);
            var links = receipt.Locations!;
            Check(links.Count == 3 && links[0].Address == "B3:C5" && links[2].Address == "D13:D14" &&
                (string)com.Own(sheet.Range["D14"]).Value2 == "A", "実Excelの出力・読戻しと予定範囲が一致");
            using (var main = new MainForm())
            {
                main.SetImport(receipt);
                main.Show();
                Capture(main, "result");
                dynamic other = com.Own(books.Add(-4167));
                Check(links[0].TryGoTo() && (string)com.Own(window.RangeSelection).Address == "$B$3:$C$5",
                    "別ブックから元の範囲に戻る");
                Check(links[2].TryGoTo() && (string)com.Own(window.RangeSelection).Address == "$D$13:$D$14",
                    "複数表から選択した範囲へ移動");
                book.Close(false);
                Check(!links[0].TryGoTo(), "元ブックを閉じた後は別ブックへ移動しない");
                other.Close(false);
            }
            using var pictures = new InsertOptionsForm("A1:B2,D1:E2", 3, areaCount: 2);
            pictures.Show();
            Capture(pictures, "pictures");
        }
        finally { app.Quit(); }
    }
}
