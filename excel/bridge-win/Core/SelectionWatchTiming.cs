namespace ExcelLive;

internal sealed class SelectionWatchTiming
{
    const int ActiveMs = 225, BackgroundMs = 700, RecentChangeMs = 900;
    long lastProbe = -BackgroundMs, activeUntil, resumeAt;
    string? previous;

    internal bool Due(long now, bool foreground) => now >= resumeAt &&
        now - lastProbe >= (foreground || now < activeUntil ? ActiveMs : BackgroundMs);

    internal void Changed(long now) => activeUntil = now + RecentChangeMs;

    internal void Pause(long now)
    {
        previous = null;
        resumeAt = now + ActiveMs;
        Changed(now);
    }

    internal bool Observe(string? key, long now)
    {
        lastProbe = now;
        bool stable = key != null && key == previous;
        previous = key;
        if (!stable) Changed(now);
        return stable;
    }
}
