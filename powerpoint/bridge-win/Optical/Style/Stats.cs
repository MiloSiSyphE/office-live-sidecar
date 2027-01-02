using System.Globalization;
using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

/// <summary>Distribution maths for style metrics, plus tolerant readers for profile JSON.</summary>
internal static class Stats
{
    /// <summary>A metric below this confidence is not trusted: profiles flag it and constraints fall back to defaults.</summary>
    public const double LowConfidence = 0.5;

    public static double R(double x) => Math.Round(x, 4);

    /// <summary>Mean, population variance (divide by n), linear-interpolated p10/p50/p90 and confidence.</summary>
    public static Dist Of(IReadOnlyList<double> samples)
    {
        var xs = samples.Where(double.IsFinite).Order().ToArray();
        if (xs.Length == 0) return new Dist(0, 0, 0, 0, 0, 0, 0);
        double mean = xs.Average();
        double variance = xs.Sum(x => (x - mean) * (x - mean)) / xs.Length;
        return new Dist(R(mean), R(variance), R(Quantile(xs, 0.1)), R(Quantile(xs, 0.5)), R(Quantile(xs, 0.9)),
            xs.Length, Confidence(xs.Length, mean, Math.Sqrt(variance)));
    }

    /// <summary>Linear interpolation between closest ranks: position h = (n - 1) * p on the sorted samples.</summary>
    public static double Quantile(double[] sorted, double p)
    {
        double h = (sorted.Length - 1) * p;
        int lo = (int)Math.Floor(h);
        int hi = Math.Min(lo + 1, sorted.Length - 1);
        return sorted[lo] + (h - lo) * (sorted[hi] - sorted[lo]);
    }

    /// <summary>
    /// confidence = (1 - e^(-n/6)) / (1 + std/|mean|), in [0,1].
    /// The first factor grows with the sample count (n=1: 0.15, n=2: 0.28, n=3: 0.39, n=5: 0.57, n=12: 0.86),
    /// so fewer than 3 samples can never pass LowConfidence. The second falls as relative dispersion grows
    /// (1.0 at zero spread, 0.5 when std equals the mean).
    /// </summary>
    public static double Confidence(int n, double mean, double std)
    {
        if (n <= 0) return 0;
        double dispersion = std / Math.Max(Math.Abs(mean), 1e-6);
        return R((1 - Math.Exp(-n / 6.0)) / (1 + dispersion));
    }

    /// <summary>Round-trips through text so numbers are element-backed and Dist.FromJson reads them back.</summary>
    public static J Json(Dist d) => JsonNode.Parse(d.ToJson().ToJsonString())!.AsObject();

    public static Dist Read(JsonNode? node)
    {
        var o = node as J ?? throw new FormatException("distribution must be an object");
        return new Dist(Num(o["mean"]), Num(o["variance"]), Num(o["p10"]), Num(o["p50"]), Num(o["p90"]), (int)Num(o["n"]), Num(o["confidence"]));
    }

    /// <summary>Reads any JSON number; GetValue&lt;double&gt; throws on in-memory int nodes.</summary>
    public static double Num(JsonNode? node, double fallback = 0) =>
        node is JsonValue v && double.TryParse(v.ToJsonString(), NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : fallback;
}
