using J = System.Text.Json.Nodes.JsonObject;

internal sealed record TweakProposal(string Id, int Moved, int FontChanged, IReadOnlyDictionary<string, double> Observed);

/// <summary>
/// HITL exit 1. After a plan is applied, watches the live slide. A hand tweak that stays unchanged for
/// <c>stableSamples</c> consecutive polls becomes ONE proposal. It is never an error: the user confirms,
/// then the Style Profile moves toward the observed state by EMA. Structural edits (shapes added or
/// removed) end tracking silently because they are not a style signal.
/// </summary>
internal sealed class ManualTweakTracker(int stableSamples = 3, double tolerance = 1.0)
{
    sealed record Tracking(string BindingId, Slide2D Suggested, string? Signature, int Streak, string? Proposed);
    Tracking? track;
    TweakProposal? pending;

    public bool Active => track != null;
    public TweakProposal? Pending => pending;

    public void Begin(string bindingId, Slide2D suggested) { track = new Tracking(bindingId, suggested, null, 0, null); pending = null; }
    public void Stop() { track = null; pending = null; }

    /// <summary>Call from the host poll with the live geometry. Returns a proposal once per stable tweak.</summary>
    public TweakProposal? Observe(string bindingId, Slide2D live)
    {
        if (track is not { } t) return null;
        if (t.BindingId != bindingId || !PlanOps.SameIds(t.Suggested, live)) { Stop(); return null; }
        var baseline = t.Suggested.Boxes.ToDictionary(b => b.Id);
        var changed = live.Boxes.Where(b => !PlanOps.Same(baseline[b.Id], b, tolerance)).ToList();
        if (changed.Count == 0) { track = t with { Signature = null, Streak = 0 }; return null; }
        string signature = string.Join(";", changed.OrderBy(b => b.Id).Select(b => $"{b.Id}:{Math.Round(b.X)},{Math.Round(b.Y)},{Math.Round(b.W)},{Math.Round(b.H)},{Math.Round(b.FontPt, 1)}"));
        int streak = signature == t.Signature ? t.Streak + 1 : 1;
        track = t with { Signature = signature, Streak = streak };
        if (streak < stableSamples || signature == t.Proposed) return null;
        track = track with { Proposed = signature };
        int fonts = changed.Count(b => Math.Abs(b.FontPt - baseline[b.Id].FontPt) > PlanOps.FontTol);
        pending = new TweakProposal(Guid.NewGuid().ToString("N"), changed.Count, fonts, StyleMetrics.Measure(live));
        return pending;
    }

    /// <summary>Confirm folds the observed state into a NEW profile version (old versions stay for rollback).</summary>
    public J Confirm(string id, J profile, double alpha = 0.3)
    {
        if (pending is not { } p || p.Id != id) throw new InvalidOperationException("没有待确认的微调，或已失效。");
        var updated = StyleEma.Update(profile, p.Observed, alpha);
        pending = null;
        if (track is { } t && t.Signature != null) track = null; // user state is now the baseline of a future Begin
        return updated;
    }

    public void Dismiss(string id)
    {
        if (pending?.Id == id) pending = null; // track keeps Proposed so the same state is not re-proposed
    }
}
