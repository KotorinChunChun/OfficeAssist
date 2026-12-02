using System.Runtime.InteropServices;

namespace OfficeAssist;

internal static class ExcelDropData
{
    internal const string ShellItems = "Shell IDList Array";
    internal const string PreferredDropEffect = "Preferred DropEffect";

    internal static string[]? Read(IDataObject? data, DragDropEffects allowed)
    {
        if ((allowed & DragDropEffects.Copy) == 0 || data is null) return null;
        try
        {
            var paths = data.GetDataPresent(DataFormats.FileDrop, false)
                ? data.GetData(DataFormats.FileDrop, false) as string[] : null;
            paths ??= ReadShellItems(data);
            return ImageFiles.Accepts(paths) || TabularInputDiscovery.Accepts(paths) ? (string[])paths!.Clone() : null;
        }
        catch (Exception ex) when (ex is ExternalException or ArgumentException or InvalidOperationException or NotSupportedException)
        { return null; }
    }

    internal static string[]? ReadClipboard(IDataObject? data)
    {
        try
        {
            if (data is null || data.GetDataPresent(DataFormats.Bitmap, false)) return null;
            if (data.GetDataPresent(PreferredDropEffect, false) &&
                ReadBytes(data.GetData(PreferredDropEffect, false), sizeof(uint), sizeof(uint)) is { } effect &&
                (effect[0] & (int)(DragDropEffects.Move | DragDropEffects.Copy)) == (int)DragDropEffects.Move)
                return null;
            return Read(data, DragDropEffects.Copy);
        }
        catch (Exception ex) when (ex is ExternalException or ArgumentException or InvalidOperationException or NotSupportedException)
        { return null; }
    }

    static string[]? ReadShellItems(IDataObject data)
    {
        if (!data.GetDataPresent(ShellItems, false) ||
            ReadBytes(data.GetData(ShellItems, false), 12, 1024 * 1024) is not { } bytes) return null;
        uint count = BitConverter.ToUInt32(bytes);
        if (count is < 1 or > 50 || bytes.Length < (count + 2) * sizeof(uint)) return null;
        var items = new string[count];
        int header = (items.Length + 2) * sizeof(uint);
        if (ReadItem(1) is not { } parent) return null;
        for (int i = 0; i < items.Length; i++)
        {
            if (ReadItem(i + 2) is not { } child ||
                Native.ShellPath(parent, child) is not { } path) return null;
            items[i] = path;
        }
        return items;

        byte[]? ReadItem(int index)
        {
            uint offset = BitConverter.ToUInt32(bytes, index * sizeof(uint));
            if (offset < header || offset > bytes.Length - sizeof(ushort)) return null;
            int start = (int)offset;
            for (int cursor = start; cursor <= bytes.Length - sizeof(ushort);)
            {
                int size = BitConverter.ToUInt16(bytes, cursor);
                if (size == 0) return bytes[start..(cursor + sizeof(ushort))];
                if (size < sizeof(ushort) || size > bytes.Length - cursor) return null;
                cursor += size;
            }
            return null;
        }
    }

    static byte[]? ReadBytes(object? value, int minimum, int maximum) => value switch
    {
        byte[] bytes when bytes.Length >= minimum && bytes.Length <= maximum => bytes,
        MemoryStream stream when stream.Length >= minimum && stream.Length <= maximum => stream.ToArray(),
        _ => null
    };
}
