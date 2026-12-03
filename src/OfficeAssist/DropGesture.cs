namespace OfficeAssist;

internal enum DropPressSource { Hook, PointerPoll, RawInput }
internal sealed record DropPress(Point Position, nint Source, DropPressSource Input = DropPressSource.Hook);

internal sealed class DropGesture
{
    DropPress? pendingPress;
    int released;
    bool wasDown;
    long? releasedAt;

    internal bool HasPendingPress => Volatile.Read(ref pendingPress) is not null;
    internal void RecordPress(Point position, nint source, DropPressSource input = DropPressSource.Hook) =>
        Interlocked.Exchange(ref pendingPress, new(position, source, input));
    internal void RecordRelease() => Interlocked.Exchange(ref released, 1);

    internal DropPress? TakePress(bool down, Point cursor, Func<Point, nint> findWindow)
    {
        if (Interlocked.Exchange(ref released, 0) != 0) wasDown = false;
        var press = Interlocked.Exchange(ref pendingPress, null);
        if (press is null && down && !wasDown) press = new(cursor, findWindow(cursor), DropPressSource.PointerPoll);
        wasDown = down || press is { Input: DropPressSource.RawInput };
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
