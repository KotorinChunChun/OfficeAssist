namespace OfficeAssist;

internal sealed class ImportProgress
{
    long? nextUpdate;

    internal bool ShouldRefresh(long now)
    {
        if (nextUpdate is { } next && now < next) return false;
        nextUpdate = now + 100;
        return true;
    }
}
