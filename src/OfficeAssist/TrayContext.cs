using KotorinToys.Integration;

namespace OfficeAssist;

internal sealed class TrayContext : ApplicationContext
{
    readonly MainForm window = new();
    readonly Icon icon = AppIcon.Create();
    readonly NotifyIcon tray;
    readonly ContextMenuStrip menu = new();
    readonly ManagementEndpoint endpoint;
    readonly ExcelDropService dropService;
    bool settingsOpen;
    public TrayContext()
    {
        _ = window.Handle;
        var toggle = new ToolStripMenuItem("Excelへのファイルドロップ・貼り付け") { Checked = true, CheckOnClick = true };
        menu.Items.Add("開く", null, (_, _) => ShowWindow());
        menu.Items.Add(toggle);
        menu.Items.Add("Excelドロップ設定", null, (_, _) => ShowSettings());
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("終了", null, (_, _) => Stop());
        tray = new NotifyIcon { Icon = icon, Text = "OfficeAssist", Visible = true, ContextMenuStrip = menu };
        tray.DoubleClick += (_, _) => ShowWindow();
        toggle.CheckedChanged += (_, _) => window.FeatureEnabled = toggle.Checked;
        dropService = new ExcelDropService(window, (message, failed) =>
        {
            window.SetResult(message);
            if (failed) tray.ShowBalloonTip(5000, "OfficeAssist", message, ToolTipIcon.Warning);
        });
        dropService.Imported += window.SetImport;
        window.FilesDropped += dropService.QueueFormDrop;
        window.FeatureChanged += enabled =>
        {
            toggle.Checked = enabled;
            dropService.Enabled = enabled;
            window.SetResult(enabled ? "待機中" : "一時停止中");
        };
        endpoint = new ManagementEndpoint("office-assist", window, ShowWindow, Stop,
            () => dropService.Busy ? "ファイルを展開中です。" : settingsOpen ? "設定画面を表示中です。" : null);
    }

    void ShowWindow()
    {
        window.Show();
        window.WindowState = FormWindowState.Normal;
        window.Activate();
    }

    void ShowSettings()
    {
        if (dropService.Busy || settingsOpen) return;
        settingsOpen = true;
        bool wasEnabled = dropService.Enabled;
        dropService.Enabled = false;
        try
        {
            using var dialog = new InsertOptionsForm("", 0, defaults: InsertSettings.Load(), settingsMode: true,
                dialogModifier: InsertSettings.LoadModifier(), behavior: InsertSettings.LoadBehavior());
            if (dialog.ShowDialog() == DialogResult.OK && dialog.Options is not null)
            {
                InsertSettings.Save(dialog.Options, dialog.Modifier, imagesNormally: dialog.ImagesNormally, tablesNormally: dialog.TablesNormally);
                window.SetResult("Excelドロップ設定を保存しました。");
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidOperationException)
        {
            window.SetResult(ex.Message);
            MessageBox.Show(ex.Message, WindowTitle.Create("Excelドロップ設定"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally { dropService.Enabled = wasEnabled; settingsOpen = false; }
    }

    void Stop() { if (dropService.Busy || settingsOpen) return; window.AllowExit = true; window.Close(); ExitThread(); }

    protected override void Dispose(bool disposing)
    {
        if (disposing) { endpoint.Dispose(); dropService.Dispose(); tray.Visible = false; tray.Dispose(); menu.Dispose(); window.Dispose(); icon.Dispose(); }
        base.Dispose(disposing);
    }
}
