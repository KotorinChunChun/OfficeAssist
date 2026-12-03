namespace OfficeAssist;

internal sealed record DropPress(Point Position, nint Source, bool FromHook = true);

internal sealed class DropGesture
{
    DropPress? pendingPress;
    bool wasDown;
    long? releasedAt;

    internal bool HasPendingPress => Volatile.Read(ref pendingPress) is not null;
    internal void RecordPress(Point position, nint source) => Interlocked.Exchange(ref pendingPress, new(position, source));

    internal DropPress? TakePress(bool down, Point cursor, Func<Point, nint> findWindow)
    {
        var press = Interlocked.Exchange(ref pendingPress, null);
        if (press is null && down && !wasDown) press = new(cursor, findWindow(cursor), FromHook: false);
        wasDown = down;
        if (down || press is not null) releasedAt = null;
        return press;
    }

    internal bool WaitForDrop(long now, bool receiving, bool overlayVisible = false)
    {
        releasedAt ??= now;
        // DragEnterが届いた場合は、ボタン解放より後に届くOLEのDropを待つ。
        return now - releasedAt.Value < (receiving ? 1000 : overlayVisible ? 120 : 45);
    }
}
