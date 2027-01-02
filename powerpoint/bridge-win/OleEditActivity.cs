internal enum OleWindowSignal { Unknown, Editor, Canvas }

// A pause in Excel focus is not a commit. Auto-finish needs a witnessed editor,
// followed by consecutive observations of the PowerPoint canvas.
internal sealed class OleEditActivity
{
    const long StartupGraceMs = 2500, ExitStableMs = 750;
    long? started, canvasSince;
    bool editorSeen, finishRequested;
    public bool Active => started.HasValue;

    public void Begin(long now)
    {
        started = now;
        editorSeen = finishRequested = false;
        canvasSince = null;
    }

    public void Reset()
    {
        started = canvasSince = null;
        editorSeen = finishRequested = false;
    }

    public void RequestFinish(long now)
    {
        if (!Active) Begin(now);
        finishRequested = true;
    }

    public bool Observe(OleWindowSignal signal, long now)
    {
        if (signal == OleWindowSignal.Editor)
        {
            if (!Active) Begin(now);
            editorSeen = true;
        }
        if (signal != OleWindowSignal.Canvas)
        {
            canvasSince = null;
            return false;
        }
        canvasSince ??= now;
        return (editorSeen || finishRequested) && now - started >= StartupGraceMs && now - canvasSince >= ExitStableMs;
    }

    public bool CanFinish(OleWindowSignal signal, long now) =>
        signal == OleWindowSignal.Canvas && (!Active || now - started >= StartupGraceMs);
}
