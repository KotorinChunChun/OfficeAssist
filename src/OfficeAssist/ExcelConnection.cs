using System.Runtime.InteropServices;

namespace OfficeAssist;

internal static class ExcelConnection
{
    internal readonly record struct ObservedWindow(nint Root, uint ThreadId, uint ProcessId)
    {
        internal bool IsCurrent => ThreadId != 0 && Native.GetWindowThreadProcessId(Root, out uint pid) == ThreadId && pid == ProcessId;
    }

    [DllImport("user32.dll")] static extern bool EnumWindows(Native.EnumWindowProc callback, nint parameter);

    internal static ObservedWindow? Observe(nint root)
    {
        if (!Native.IsUsableExcelRoot(root)) return null;
        uint thread = Native.GetWindowThreadProcessId(root, out uint pid);
        return thread == 0 ? null : new ObservedWindow(root, thread, pid);
    }

    internal static (nint Root, nint Sheet) DropTarget(ObservedWindow? lastExcel)
    {
        static nint Worksheet(nint root) => Native.IsUsableExcelRoot(root)
            ? Native.VisibleExcelSheet(root, Point.Empty).Handle : 0;
        if (lastExcel is { } previous)
        {
            nint selected = previous.IsCurrent ? Worksheet(previous.Root) : 0;
            return selected != 0 ? (previous.Root, selected) : default;
        }
        (nint Root, nint Sheet) only = default;
        EnumWindows((root, _) =>
        {
            nint sheet = Worksheet(root);
            if (sheet == 0) return true;
            if (only.Root != 0) { only = default; return false; }
            only = (root, sheet);
            return true;
        }, 0);
        return only;
    }
    internal static IReadOnlyList<(int Pid, nint Handle)> Windows()
    {
        var result = new List<(int, nint)>(); var seen = new HashSet<uint>();
        EnumWindows((root, _) =>
        {
            if (Native.ClassName(root) != "XLMAIN") return true;
            Native.GetWindowThreadProcessId(root, out uint pid);
            if (seen.Contains(pid)) return true;
            Native.EnumChildWindows(root, (child, _) => { if (Native.ClassName(child) == "EXCEL7") { result.Add(((int)pid, child)); seen.Add(pid); return false; } return true; }, 0);
            return true;
        }, 0);
        return result;
    }
    internal static object Attach(ComScope com, nint handle)
    {
        var iid = new Guid("00020400-0000-0000-C000-000000000046");
        Marshal.ThrowExceptionForHR(Native.AccessibleObjectFromWindow(handle, 0xFFFFFFF0, ref iid, out object window));
        return com.Own(window);
    }
}
