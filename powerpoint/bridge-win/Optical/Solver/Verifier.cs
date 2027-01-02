internal sealed record Violation(string Type, int[] Ids, double Magnitude);

/// <summary>Checks the applied geometry, including overlap with fixed objects and native media.</summary>
internal static class Verifier
{
    const double Eps = 0.01;
    const double TextInset = 7.2;

    public static bool IsBackdrop(ShapeBox b, Slide2D s) => !b.HasText && b.Kind is "shape" or "picture" &&
        b.X <= Eps && b.Y <= Eps && b.Right >= s.Width - Eps && b.Bottom >= s.Height - Eps;
    public static bool Immovable(ShapeBox b, Slide2D s) => b.Locked || IsBackdrop(b, s);

    public static double NeededWidth(ShapeBox box) => Math.Max(box.TextMinWidth, 2 * TextInset + 0.6 * box.FontPt);

    // The estimate also covers offline geometry and text without an Office measurement.
    public static double NeededHeight(ShapeBox box, double lineSpacing)
    {
        double usable = Math.Max(1, box.W - 2 * TextInset);
        double lines = Math.Max(box.TextLineCount, Math.Ceiling(box.TextChars * 0.6 * box.FontPt / usable - 1e-9));
        return Math.Max(box.TextMinHeight, lines * box.FontPt * lineSpacing + TextInset);
    }

    /// <summary>Negative separation means the rectangles intersect by that many points on their easiest axis.</summary>
    public static double Separation(ShapeBox a, ShapeBox b) =>
        Math.Max(Math.Max(b.X - a.Right, a.X - b.Right), Math.Max(b.Y - a.Bottom, a.Y - b.Bottom));

    public static double Overlap(ShapeBox a, ShapeBox b, Slide2D slide) =>
        IsBackdrop(a, slide) || IsBackdrop(b, slide) ? 0 : Math.Max(0, -Separation(a, b));

    public static IReadOnlyList<Violation> Check(Slide2D s, Constraints c, double hardMinFont)
    {
        var found = new List<Violation>();
        double l = c.MarginLeft, t = c.MarginTop, r = s.Width - c.MarginRight, b = s.Height - c.MarginBottom;
        foreach (var x in s.Boxes)
        {
            if (!Immovable(x, s))
            {
                double m = Math.Max(0, l - x.X) + Math.Max(0, t - x.Y) + Math.Max(0, x.Right - r) + Math.Max(0, x.Bottom - b);
                if (m > Eps) found.Add(new Violation("margin", [x.Id], m));
                if (x.HasText && x.FontPt < hardMinFont - Eps) found.Add(new Violation("font", [x.Id], hardMinFont - x.FontPt));
            }
            if (!x.HasText) continue;
            double width = NeededWidth(x), height = NeededHeight(x, c.LineSpacing);
            if (width > x.W + Eps) found.Add(new Violation("text_width", [x.Id], width - x.W));
            if (height > x.H + Eps) found.Add(new Violation("overflow", [x.Id], height - x.H));
        }
        for (int i = 0; i < s.Boxes.Count; i++)
            for (int j = i + 1; j < s.Boxes.Count; j++)
            {
                ShapeBox a = s.Boxes[i], d = s.Boxes[j];
                double overlap = Overlap(a, d, s);
                if (overlap > Eps) found.Add(new Violation("overlap", [a.Id, d.Id], overlap));
            }
        return found;
    }

    public static Slide2D Apply(Slide2D s, Plan p) => PlanOps.Apply(s, p);
}
