using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeAssist;

internal static class Native
{
    [StructLayout(LayoutKind.Sequential)]
    internal struct Rect { public int Left, Top, Right, Bottom; public readonly Rectangle Bounds => Rectangle.FromLTRB(Left, Top, Right, Bottom); }
    internal delegate bool EnumWindowProc(nint hwnd, nint parameter);
    [StructLayout(LayoutKind.Sequential)]
    struct GuiThreadInfo
    {
        internal int Size;
        internal uint Flags;
        internal nint Active, Focus, Capture, MenuOwner, MoveSize, Caret;
        internal Rect CaretRect;
    }
    [DllImport("user32.dll")] internal static extern short GetAsyncKeyState(int key);
    [DllImport("user32.dll")] internal static extern bool GetCursorPos(out Point point);
    [DllImport("user32.dll")] internal static extern nint WindowFromPoint(Point point);
    [DllImport("user32.dll")] internal static extern nint GetForegroundWindow();
    [DllImport("user32.dll")] internal static extern nint GetAncestor(nint hwnd, uint flags);
    [DllImport("user32.dll")] internal static extern nint GetParent(nint hwnd);
    [DllImport("user32.dll")] internal static extern bool GetWindowRect(nint hwnd, out Rect rect);
    [DllImport("user32.dll")] internal static extern bool SetWindowPos(nint hwnd, nint after, int x, int y, int width, int height, uint flags);
    [DllImport("user32.dll")] internal static extern uint GetDpiForWindow(nint hwnd);
    [DllImport("user32.dll")] internal static extern bool IsWindowVisible(nint hwnd);
    [DllImport("user32.dll")] internal static extern bool IsWindowEnabled(nint hwnd);
    [DllImport("user32.dll")] internal static extern bool EnableWindow(nint hwnd, bool enabled);
    [DllImport("user32.dll")] internal static extern bool IsWindow(nint hwnd);
    [DllImport("user32.dll")] internal static extern bool EnumChildWindows(nint hwnd, EnumWindowProc callback, nint parameter);
    [DllImport("user32.dll")] internal static extern uint GetClipboardSequenceNumber();
    [DllImport("user32.dll")] internal static extern bool IsClipboardFormatAvailable(uint format);
    [DllImport("user32.dll")] static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(nint hwnd, StringBuilder name, int count);
    [DllImport("user32.dll")] internal static extern uint GetWindowThreadProcessId(nint hwnd, out uint pid);
    [DllImport("oleacc.dll")] internal static extern int AccessibleObjectFromWindow(nint hwnd, uint id, ref Guid iid, [MarshalAs(UnmanagedType.Interface)] out object result);
    [DllImport("shell32.dll")] static extern nint ILCombine(byte[] parent, byte[] child);
    [DllImport("shell32.dll")] static extern void ILFree(nint item);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)] static extern bool SHGetPathFromIDListEx(nint item, StringBuilder path, uint length, uint options);

    internal static string? ShellPath(byte[] parent, byte[] child)
    {
        nint item = ILCombine(parent, child);
        if (item == 0) return null;
        try
        {
            var path = new StringBuilder(32768);
            if (!SHGetPathFromIDListEx(item, path, (uint)path.Capacity, 0)) return null;
            var resolved = path.ToString();
            return Path.IsPathFullyQualified(resolved) ? resolved : null;
        }
        finally { ILFree(item); }
    }

    internal static nint FocusedExcelSheet()
    {
        var info = new GuiThreadInfo { Size = Marshal.SizeOf<GuiThreadInfo>() };
        // 通常のセル選択でもExcelはキャレット用のHWNDを保持する。編集中はワークシートとは別の窓がフォーカスを持つ。
        if (!GetGUIThreadInfo(0, ref info) || info.Flags != 0 || info.Focus == 0 ||
            !IsUsableExcelRoot(info.Active) || GetAncestor(info.Focus, 2) != info.Active ||
            ClassName(info.Focus) != "EXCEL7") return 0;
        return info.Focus;
    }

    internal static string ClassName(nint hwnd)
    {
        var name = new StringBuilder(256);
        GetClassName(hwnd, name, name.Capacity);
        return name.ToString();
    }

    internal static bool IsExternalImageDragSource(nint hwnd)
    {
        if (hwnd == 0) return false;
        nint root = GetAncestor(hwnd, 2 /* GA_ROOT */);
        if (root == 0) return false;
        GetWindowThreadProcessId(root, out uint pid);
        return ImageDragOrigin.IsEligible(ClassName(root), pid, (uint)Environment.ProcessId);
    }

    // 受信可否には使わない。既存のExplorer起点に限り原本へのリンク選択を維持する。
    internal static bool IsExplorer(nint hwnd)
    {
        GetWindowThreadProcessId(hwnd, out uint pid);
        try { using var process = Process.GetProcessById((int)pid); return process.ProcessName.Equals("explorer", StringComparison.OrdinalIgnoreCase); }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or System.ComponentModel.Win32Exception) { return false; }
    }

    internal static nint ExcelRootAt(Point point)
    {
        nint root = GetAncestor(WindowFromPoint(point), 2);
        return IsUsableExcelRoot(root) ? root : 0;
    }

    internal static bool IsUsableExcelRoot(nint root) => root != 0 && IsWindowVisible(root)
        && IsWindowEnabled(root) && ClassName(root) == "XLMAIN";

    internal static (nint Handle, Rectangle Bounds) VisibleExcelSheet(nint root, Point point)
    {
        (nint Handle, Rectangle Bounds) sheet = default;
        EnumChildWindows(root, (child, _) =>
        {
            if (ClassName(child) != "EXCEL7" || !IsWindowVisible(child) || !GetWindowRect(child, out var rect)) return true;
            Rectangle bounds = rect.Bounds;
            if (bounds.Width <= 0 || bounds.Height <= 0) return true;
            if (sheet.Handle == 0 || bounds.Contains(point)) sheet = (child, bounds);
            return !bounds.Contains(point);
        }, 0);
        return sheet;
    }
}
