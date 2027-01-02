using J = System.Text.Json.Nodes.JsonObject;

/// <summary>Maps a Style Profile onto solver Constraints. Any metric that is missing or low-confidence keeps its default.</summary>
internal static class StyleConstraints
{
    public static Constraints From(J? profile, double slideW, double slideH)
    {
        var defaults = Constraints.Default(slideW, slideH);
        double Edge(string metric, double dimension, double fallback) =>
            Metric(profile, metric) is { } d ? Math.Clamp(d.P50, dimension * 0.02, dimension * 0.15) : fallback;
        return defaults with
        {
            MarginLeft = Edge("marginLeft", slideW, defaults.MarginLeft),
            MarginRight = Edge("marginRight", slideW, defaults.MarginRight),
            MarginTop = Edge("marginTop", slideH, defaults.MarginTop),
            MarginBottom = Edge("marginBottom", slideH, defaults.MarginBottom),
            MinFontPt = Metric(profile, "bodyFontPt") is { } font ? Math.Clamp(Math.Floor(font.P10), 10, 11) : defaults.MinFontPt,
            MinGap = Metric(profile, "objectGap") is { } gap ? Math.Clamp(gap.P10, 2, 24) : defaults.MinGap,
            LineSpacing = Metric(profile, "lineSpacing") is { } line ? Math.Clamp(line.P50, 1.0, 1.6) : defaults.LineSpacing,
        };
    }

    static Dist? Metric(J? profile, string name) =>
        profile?["metrics"]?[name] is J node && Stats.Read(node) is { Confidence: >= Stats.LowConfidence } d ? d : null;
}
