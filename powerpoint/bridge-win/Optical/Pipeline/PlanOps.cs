/// <summary>Small geometry helpers shared by the pipeline and the tweak tracker.</summary>
internal static class PlanOps
{
    public const double Tol = 0.5, FontTol = 0.1;

    public static Slide2D LockOutside(Slide2D slide, IReadOnlySet<int>? selectedIds) =>
        selectedIds is not { Count: > 0 } ? slide : slide with
        {
            Boxes = slide.Boxes.Select(b => selectedIds.Contains(b.Id) ? b : b with { Locked = true }).ToArray(),
        };

    public static Slide2D Apply(Slide2D slide, Plan plan)
    {
        var byId = plan.Moves.ToDictionary(m => m.Id);
        var boxes = slide.Boxes.Select(b => byId.TryGetValue(b.Id, out var m)
            ? b with { X = m.X, Y = m.Y, W = m.W, H = m.H, FontPt = m.FontPt > 0 ? m.FontPt : b.FontPt }
            : b).ToList();
        return slide with { Boxes = boxes };
    }

    /// <summary>Moves needed to turn <paramref name="before"/> into <paramref name="after"/> (same shape ids).</summary>
    public static Plan Diff(Slide2D before, Slide2D after)
    {
        var old = before.Boxes.ToDictionary(b => b.Id);
        var moves = new List<Move>();
        foreach (var b in after.Boxes)
            if (old.TryGetValue(b.Id, out var o) && !Same(o, b, 0, 0))
                moves.Add(new Move(b.Id, b.X, b.Y, b.W, b.H, b.FontPt != o.FontPt ? b.FontPt : 0));
        return new Plan(moves);
    }

    public static bool Same(ShapeBox a, ShapeBox b, double tol = Tol, double fontTol = FontTol) =>
        Math.Abs(a.X - b.X) <= tol && Math.Abs(a.Y - b.Y) <= tol && Math.Abs(a.W - b.W) <= tol && Math.Abs(a.H - b.H) <= tol
        && Math.Abs(a.FontPt - b.FontPt) <= fontTol;

    /// <summary>Same shape ids and geometry, and the same amount of text in each.</summary>
    public static bool IsTextBreak(char ch) => ch is '\r' or '\n' or '\v';
    public static int CountText(string text) => text.Count(ch => !IsTextBreak(ch));

    public static bool SameSlide(Slide2D a, Slide2D b, double tol = Tol, bool compareFonts = true)
    {
        if (a.Boxes.Count != b.Boxes.Count || Math.Abs(a.Width - b.Width) > tol || Math.Abs(a.Height - b.Height) > tol) return false;
        var other = b.Boxes.ToDictionary(x => x.Id);
        foreach (var x in a.Boxes)
            if (!other.TryGetValue(x.Id, out var y) || !Same(compareFonts ? x : x with { FontPt = y.FontPt }, y, tol) || x.TextChars != y.TextChars || (compareFonts && x.MixedFonts != y.MixedFonts)) return false;
        return true;
    }

    public static bool SameIds(Slide2D a, Slide2D b) =>
        a.Boxes.Count == b.Boxes.Count && a.Boxes.Select(x => x.Id).OrderBy(x => x).SequenceEqual(b.Boxes.Select(x => x.Id).OrderBy(x => x));
}
