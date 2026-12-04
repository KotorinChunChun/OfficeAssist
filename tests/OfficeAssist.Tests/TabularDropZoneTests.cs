using OfficeAssist;
using System.Reflection;
using System.Runtime.InteropServices;

internal static partial class Program
{
    [DllImport("user32.dll")]
    static extern nint GetWindow(nint handle, uint command);

    static void TabularDropZoneTests()
    {
        var sheet = Rectangle.FromLTRB(1744, 249, 2598, 696);
        const int bottomBand = 31;
        ImportDestination? At(int x, int y, bool hasCell = false) =>
            ExcelTableDropSite.PreferredDestination(ExcelTableDropSite.Zone(new(x, y), sheet, bottomBand), hasCell);

        Check(At(1800, 300, true) is null && new TabularDropProfile(ImportDestination.Selection).ForNewDrop(At(1800, 300, true)).Destination == ImportDestination.Selection,
            "実セルへのドロップでは指定セルを含む従来の設定を使う");
        Check(At(1800, 665) == ImportDestination.NewSheet && At(2430, 680) == ImportDestination.NewSheet && At(1900, 704) == ImportDestination.NewSheet,
            "シートタブ・横スクロールバー・ステータスバーは新しいシート");
        Check(At(2000, 60) == ImportDestination.NewBook && At(2000, 224) == ImportDestination.NewBook && At(1800, 300) == ImportDestination.NewBook,
            "リボン・数式バー・セルを特定できない場所は新しいブック");
        Check(At(1800, 664, true) is null && ExcelTableDropSite.Zone(new(1800, 704), Rectangle.Empty, 0) == ExcelTableDropZone.Other,
            "下部の直前のセルを保持し、グリッドがない場合は新しいブック");
        var saved = new TabularDropProfile(ImportDestination.AppendSameSheet);
        Check(saved.ForNewDrop(At(1800, 704)).Destination == ImportDestination.NewSheet && saved.ForNewDrop(At(2000, 60)).Destination == ImportDestination.NewBook,
            "セル以外の位置による既定値は保存済みの展開先より優先");

        using var overlay = new DropOverlay { ImageBounds = sheet };
        int accepted = 0;
        overlay.FilesDropped += (_, _, _) => { accepted++; return true; };
        DragDropEffects Raise(string method, string file, Point position, DragDropEffects allowed = DragDropEffects.Copy)
        {
            var data = new DataObject(); data.SetData(DataFormats.FileDrop, false, new[] { file });
            var args = new DragEventArgs(data, 0, position.X, position.Y, allowed, DragDropEffects.None);
            typeof(Control).GetMethod(method, BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(overlay, [args]);
            return args.Effect;
        }
        DragDropEffects DropOnRibbon(string file)
        {
            var ribbon = new Point(2000, 60);
            Raise("OnDragEnter", file, ribbon);
            return Raise("OnDragDrop", file, ribbon);
        }
        Check(DropOnRibbon("test.png") == DragDropEffects.None && DropOnRibbon("test.tsv") == DragDropEffects.Copy && accepted == 1,
            "リボンへのドロップはTSVを受け付け、画像の対象をシート内に保つ");

        var workArea = Screen.PrimaryScreen!.WorkingArea;
        overlay.Bounds = new(workArea.Left + 20, workArea.Top + 20, 360, 180);
        overlay.ImageBounds = Rectangle.Inflate(overlay.Bounds, -20, -35);
        overlay.Show();
        var inside = new Point(overlay.ImageBounds.Left + 40, overlay.ImageBounds.Top + 20);
        var outside = new Point(inside.X, overlay.Top + 10);
        Form? Guide() => Application.OpenForms.Cast<Form>().SingleOrDefault(form => form.Text == WindowTitle.Create("OfficeAssistでインポート"));
        bool GuideBehindReceiver(Form guide)
        {
            var visited = new HashSet<nint>();
            for (nint window = guide.Handle; window != 0 && visited.Add(window); window = GetWindow(window, 3 /* GW_HWNDPREV */))
                if (window == overlay.Handle) return true;
            return false;
        }
        void Leave() => typeof(Control).GetMethod("OnDragLeave", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(overlay, [EventArgs.Empty]);

        Check(Raise("OnDragEnter", "test.png", outside) == DragDropEffects.None && Guide() is not { Visible: true },
            "シート外の画像ドラッグでは案内を出さない");
        Check(Raise("OnDragOver", "test.png", inside) == DragDropEffects.Copy, "シート内では画像のコピーを受け付ける");
        var imageGuide = Guide();
        Check(imageGuide is { Visible: true, Opacity: > 0 and < 1 } && imageGuide.Bounds == overlay.ImageBounds,
            "画像では半透明の案内をシートだけに出す");
        Check(GuideBehindReceiver(imageGuide!), "画像の受け取り窓を案内の手前に保つ");
        Check(Raise("OnDragOver", "test.png", outside) == DragDropEffects.None && Guide() is not { Visible: true },
            "画像がシート外へ移動すると案内を消す");
        Check(Raise("OnDragEnter", "test.tsv", outside) == DragDropEffects.Copy && Guide() is { Visible: true } tableGuide
            && tableGuide.Bounds == overlay.Bounds && GuideBehindReceiver(tableGuide),
            "TSVではExcelウィンドウ全体に半透明の案内を出し、受け取り窓を案内の手前に保つ");
        Leave();
        Check(Guide() is { Visible: true } && Raise("OnDragEnter", "test.tsv", outside) == DragDropEffects.Copy,
            "OLEが一時的に出入りしても案内を点滅させない");
        Leave();
        PumpUntil(() => Guide() is not { Visible: true }, "OLEが戻らなければ案内を消す");
        Check(Raise("OnDragEnter", "test.tsv", outside, DragDropEffects.Move) == DragDropEffects.None && Guide() is not { Visible: true },
            "コピーを許可しないドラッグでは案内を出さない");
        Raise("OnDragEnter", "test.tsv", outside);
        Check(Raise("OnDragDrop", "test.tsv", outside) == DragDropEffects.Copy && Guide() is not { Visible: true } && !overlay.Visible,
            "ドロップ確定で案内と受信窓を消す");
        overlay.Show();
        Raise("OnDragEnter", "test.tsv", outside);
        overlay.Reset();
        Check(Guide() is not { Visible: true } && !overlay.Visible, "キャンセル時も案内と受信窓を消す");
    }
}
