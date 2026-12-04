namespace OfficeAssist;

internal sealed class DropOverlay : BrandedForm
{
    internal event Func<string[], Point, int, bool>? FilesDropped;
    internal event Action? Rejected;
    internal event Action<DropStage>? Progress;
    internal bool Receiving => pendingFiles is not null;
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    internal Rectangle ImageBounds { get; set; }
    readonly ImportGuide guide = new();
    readonly System.Windows.Forms.Timer guideLeave = new() { Interval = 80 };
    string[]? pendingFiles;
    bool tables;

    internal DropOverlay()
    {
        Text = WindowTitle.Create("ファイルドロップ");
        FormBorderStyle = FormBorderStyle.None;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.Manual;
        TopMost = true;
        BackColor = Color.White;
        Opacity = 0.015; // 完全透明ではヒットテストを通過するため微小な不透明度を保つ。
        AllowDrop = true;
        guideLeave.Tick += (_, _) => HideGuide();
        DragEnter += (_, e) =>
        {
            pendingFiles = ExcelDropData.Read(e.Data, e.AllowedEffect);
            if (pendingFiles is not null)
            {
                Progress?.Invoke(DropStage.OleEnter);
                tables = !ImageFiles.Accepts(pendingFiles);
                UpdateGuide(e);
            }
            else { UpdateGuide(e); Progress?.Invoke(DropStage.OleUnsupported); Rejected?.Invoke(); }
        };
        DragOver += (_, e) => UpdateGuide(e);
        // OLEは同じ位置でもDragLeave/DragEnterを送る。表示を維持し、最後に受け取ったデータだけを無効にする。
        DragLeave += (_, _) =>
        {
            pendingFiles = null;
            if (guide.Visible) guideLeave.Start();
            Progress?.Invoke(DropStage.OleLeave);
        };
        DragDrop += (_, e) =>
        {
            HideGuide();
            Progress?.Invoke(DropStage.OleDrop);
            var files = pendingFiles;
            try
            {
                e.Effect = DragDropEffects.None;
                if (files is not null && CanDrop(e)
                    && FilesDropped?.Invoke(files, new Point(e.X, e.Y), e.KeyState) == true)
                    e.Effect = DragDropEffects.Copy;
            }
            finally { Reset(); }
        };
    }

    bool CanDrop(DragEventArgs e) => pendingFiles is not null && (e.AllowedEffect & DragDropEffects.Copy) != 0
        && (tables || ImageBounds.Contains(e.X, e.Y));

    void UpdateGuide(DragEventArgs e)
    {
        bool accepts = CanDrop(e);
        e.Effect = accepts ? DragDropEffects.Copy : DragDropEffects.None;
        if (!accepts || !Visible)
        {
            HideGuide();
            return;
        }

        guideLeave.Stop();
        Rectangle area = tables ? Bounds : Rectangle.Intersect(Bounds, ImageBounds);
        if (guide.Visible && guide.Bounds == area) return;
        guide.Bounds = area;
        if (!guide.Visible) guide.Show();
        // OLEを受け取るウィンドウの背面に案内を置き、ドロップ先のヒット判定を維持する。
        const uint noSizeMoveOrActivate = 0x0013;
        if (!Native.SetWindowPos(guide.Handle, Handle, 0, 0, 0, 0, noSizeMoveOrActivate)) HideGuide();
    }

    void HideGuide()
    {
        guideLeave.Stop();
        if (guide.Visible) guide.Hide();
    }

    internal void Reset()
    {
        pendingFiles = null;
        HideGuide();
        if (Visible) Hide();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            guideLeave.Dispose();
            guide.Dispose();
        }
        base.Dispose(disposing);
    }

    protected override bool ShowWithoutActivation => true;
    protected override CreateParams CreateParams
    {
        get { var parameters = base.CreateParams; parameters.ExStyle |= 0x08000000 | 0x80; return parameters; }
    }

    sealed class ImportGuide : BrandedForm
    {
        const string Caption = "OfficeAssistでインポート";

        internal ImportGuide()
        {
            Text = WindowTitle.Create(Caption);
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            TopMost = true;
            BackColor = Color.FromArgb(12, 37, 76);
            Opacity = 0.58;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            int fontHeight = (int)Math.Round(24 * DeviceDpi / 96.0);
            using var font = new Font(Font.FontFamily, fontHeight, FontStyle.Bold, GraphicsUnit.Pixel);
            TextRenderer.DrawText(e.Graphics, Caption, font, ClientRectangle, Color.White,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
        }

        protected override bool ShowWithoutActivation => true;
        protected override CreateParams CreateParams
        {
            get { var parameters = base.CreateParams; parameters.ExStyle |= 0x08000000 | 0x80 | 0x20; return parameters; }
        }
    }
}
