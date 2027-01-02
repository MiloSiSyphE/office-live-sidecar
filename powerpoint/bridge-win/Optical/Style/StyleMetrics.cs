/// <summary>
/// The one definition of every per-slide style observation. The extractor measures reference decks with it and the
/// live HITL tracker measures the user's slide with it, so both feed the same distributions.
/// </summary>
internal static class StyleMetrics
{
    public const int Cols = 24, Rows = 16;
    const double BackdropShare = 0.9;   // a shape this large is a backdrop, not content
    const int MaxBoxes = 400;           // bounds the pairwise gap search

    /// <summary>Boxes that count as content: non-empty and not a full-slide backdrop.</summary>
    public static List<ShapeBox> Content(Slide2D slide)
    {
        double area = slide.Width * slide.Height;
        return area <= 0 ? [] : slide.Boxes.Where(b => b.W > 0 && b.H > 0 && b.W * b.H < BackdropShare * area).Take(MaxBoxes).ToList();
    }

    /// <summary>
    /// Keys: marginLeft/Right/Top/Bottom (content extents to slide edges, pt), titleFontPt, bodyFontPt (size carried by
    /// the most characters), lineSpacing (the argument, when &gt; 0), whitespaceRatio (1 - covered share of a 24x16
    /// grid, a cell is covered when its centre lies in a content box), objectGap (mean nearest-neighbour distance
    /// between non-overlapping boxes, pt). A key is omitted when the slide cannot yield it.
    /// </summary>
    public static IReadOnlyDictionary<string, double> Measure(Slide2D slide, double lineSpacing = 0)
    {
        var m = new Dictionary<string, double>();
        var content = Content(slide);
        if (content.Count == 0) return m;
        m["marginLeft"] = Math.Max(0, content.Min(b => b.X));
        m["marginRight"] = Math.Max(0, slide.Width - content.Max(b => b.Right));
        m["marginTop"] = Math.Max(0, content.Min(b => b.Y));
        m["marginBottom"] = Math.Max(0, slide.Height - content.Max(b => b.Bottom));
        if (Dominant(content.Where(b => b.Kind == "title")) is double title) m["titleFontPt"] = title;
        if (Dominant(content.Where(b => b.Kind is "body" or "text")) is double body) m["bodyFontPt"] = body;
        if (lineSpacing > 0) m["lineSpacing"] = lineSpacing;
        m["whitespaceRatio"] = 1 - Coverage(slide, content);
        if (Gap(content) is double gap) m["objectGap"] = gap;
        return m;
    }

    static double? Dominant(IEnumerable<ShapeBox> boxes) =>
        boxes.Where(b => b.HasText).GroupBy(b => b.FontPt)
            .OrderByDescending(g => g.Sum(b => b.TextChars)).ThenBy(g => g.Key).FirstOrDefault()?.Key;

    static double Coverage(Slide2D slide, List<ShapeBox> content)
    {
        var hit = new bool[Cols * Rows];
        double cw = slide.Width / Cols, ch = slide.Height / Rows;
        foreach (var b in content)
            for (int c = 0; c < Cols; c++)
                for (int r = 0; r < Rows; r++)
                {
                    double cx = (c + 0.5) * cw, cy = (r + 0.5) * ch;
                    if (cx >= b.X && cx <= b.Right && cy >= b.Y && cy <= b.Bottom) hit[r * Cols + c] = true;
                }
        return hit.Count(h => h) / (double)hit.Length;
    }

    static double? Gap(List<ShapeBox> content)
    {
        var nearest = new List<double>();
        foreach (var a in content)
        {
            double best = double.MaxValue;
            foreach (var b in content)
            {
                if (ReferenceEquals(a, b)) continue;
                double dx = Math.Max(0, Math.Max(a.X, b.X) - Math.Min(a.Right, b.Right));
                double dy = Math.Max(0, Math.Max(a.Y, b.Y) - Math.Min(a.Bottom, b.Bottom));
                double d = Math.Sqrt(dx * dx + dy * dy);
                if (d > 0 && d < best) best = d;
            }
            if (best < double.MaxValue) nearest.Add(best);
        }
        return nearest.Count == 0 ? null : nearest.Average();
    }
}
