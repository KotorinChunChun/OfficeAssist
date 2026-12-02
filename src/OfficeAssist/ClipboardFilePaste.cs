using System.Runtime.InteropServices;

namespace OfficeAssist;

internal sealed class ClipboardFilePaste
{
    const uint FileDropFormat = 15;
    internal sealed record Request(nint Sheet, string[] Files, int KeyState);
    sealed record Snapshot(uint Sequence, string[]? Files);

    readonly uint shellFormat = (uint)DataFormats.GetFormat(ExcelDropData.ShellItems).Id;
    Snapshot? snapshot;
    Request? pending;

    internal void Update()
    {
        uint sequence = Native.GetClipboardSequenceNumber();
        if (sequence == 0 || sequence == Volatile.Read(ref snapshot)?.Sequence) return;
        try
        {
            // CF_HDROP、またはシェルの選択項目だけを確認する。
            var files = Native.IsClipboardFormatAvailable(FileDropFormat) || Native.IsClipboardFormatAvailable(shellFormat)
                ? ExcelDropData.ReadClipboard(Clipboard.GetDataObject()) : null;
            if (sequence == Native.GetClipboardSequenceNumber())
                Volatile.Write(ref snapshot, new(sequence, files));
        }
        catch (ExternalException) { } // 別アプリが使用中なら次のタイマーで試す。
    }

    internal bool TryQueue(int keyState)
    {
        var cached = Volatile.Read(ref snapshot);
        if (cached?.Files is not { } files || cached.Sequence != Native.GetClipboardSequenceNumber()) return false;
        nint sheet = Native.FocusedExcelSheet();
        return sheet != 0 && Interlocked.CompareExchange(ref pending, new(sheet, files, keyState), null) is null;
    }

    internal Request? Take() => Interlocked.Exchange(ref pending, null);

    internal void Reset()
    {
        Volatile.Write(ref snapshot, null);
        Take();
    }
}
