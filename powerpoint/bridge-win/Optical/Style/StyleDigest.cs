using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using J = System.Text.Json.Nodes.JsonObject;

/// <summary>
/// Model input is limited to statistics, layout tokens and bounded typeface names from style metadata.
/// </summary>
internal static class StyleDigest
{
    static readonly Regex Rgb = new("^#[0-9A-F]{6}$"), Key = new("^[a-z+-]{1,24}$");

    public static string ForLlm(J profile)
    {
        var metrics = new J();
        foreach (var metric in StyleModeler.MetricNames)
        {
            if (profile["metrics"]?[metric] is J node) metrics[metric] = Distribution(Stats.Read(node));
        }
        var sources = (profile["sources"] as JsonArray)?.OfType<J>().ToList() ?? [];
        var palette = (profile["palette"] as JsonArray)?.OfType<J>().Where(p => Rgb.IsMatch(p["rgb"]?.ToString() ?? ""))
            .Select(p => (JsonNode)new J { ["rgb"] = p["rgb"]!.ToString(), ["share"] = Stats.R(Stats.Num(p["share"])) }).ToArray() ?? [];
        var archetypes = (profile["archetypes"] as JsonArray)?.OfType<J>().Where(a => Key.IsMatch(a["key"]?.ToString() ?? ""))
            .Select(a => (JsonNode)new J { ["key"] = a["key"]!.ToString(), ["count"] = (int)Stats.Num(a["count"]) }).ToArray() ?? [];
        var known = StyleModeler.MetricNames.Append("singleDeck").ToHashSet();
        var lowConfidence = (profile["lowConfidence"] as JsonArray)?.Select(x => x?.ToString() ?? "").Where(known.Contains) ?? [];

        var digest = new J
        {
            ["decks"] = sources.Count,
            ["slides"] = sources.Sum(s => (int)Stats.Num(s["slides"])),
            ["metrics"] = metrics,
            ["palette"] = new JsonArray(palette),
            ["archetypes"] = new JsonArray(archetypes),
            ["lowConfidence"] = StyleModeler.Arr(lowConfidence),
        };
        if (profile["fontFamily"] is J fonts)
        {
            JsonArray Samples(string key) => new((fonts[key] as JsonArray ?? []).OfType<J>()
                .Select(f => (Name: StyleModeler.FontName((f["family"] as JsonValue)?.ToString()), Count: Stats.Num(f["count"])))
                .Where(f => f.Name != null && double.IsFinite(f.Count) && f.Count > 0).Take(StyleModeler.MaxFontFamilies)
                .Select(f => (JsonNode)new J { ["family"] = f.Name, ["count"] = f.Count }).ToArray());
            var titles = Samples("titleFonts");
            var bodies = Samples("bodyFonts");
            if (titles.Count > 0 || bodies.Count > 0)
                digest["fontFamily"] = new J
                {
                    ["titleFonts"] = titles, ["bodyFonts"] = bodies,
                    ["recommendedTitle"] = titles.FirstOrDefault()?["family"]?.DeepClone(),
                    ["recommendedBody"] = bodies.FirstOrDefault()?["family"]?.DeepClone(),
                };
        }
        if (profile["cornerRadius"] is J radius && Stats.Read(radius) is { N: > 0 } d)
            digest["cornerRadius"] = Distribution(d);
        return digest.ToJsonString(Wire.Json);
    }

    static J Distribution(Dist d) => new()
    {
        ["mean"] = Stats.R(d.Mean), ["std"] = Stats.R(d.Std), ["p10"] = d.P10, ["p50"] = d.P50,
        ["p90"] = d.P90, ["n"] = d.N, ["confidence"] = d.Confidence,
    };
}
