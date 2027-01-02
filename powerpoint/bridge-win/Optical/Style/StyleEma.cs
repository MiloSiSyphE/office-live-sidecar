using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

/// <summary>
/// HITL exit 1: a manual tweak is the strongest preference signal, so it pulls the profile toward the user's value
/// instead of being treated as an error.
/// </summary>
internal static class StyleEma
{
    const double Z90 = 1.2816;   // standard-normal 10th/90th percentile, used when the old spread was zero

    /// <summary>
    /// Returns a new profile version. Metrics not named in <paramref name="observed"/>, or unknown to the profile, are untouched.
    /// When nothing applies the profile comes back unchanged (no empty version).
    /// </summary>
    public static J Update(J profile, IReadOnlyDictionary<string, double> observed, double alpha = 0.3)
    {
        if (!(alpha > 0 && alpha <= 1)) throw new ArgumentOutOfRangeException(nameof(alpha), "alpha must be in (0, 1]");
        var next = (J)profile.DeepClone();
        var metrics = next["metrics"] as J ?? throw new FormatException("profile has no metrics");
        int applied = 0;
        foreach (var (name, x) in observed)
        {
            if (!double.IsFinite(x) || metrics[name] is not J node) continue;
            metrics[name] = Stats.Json(Step(Stats.Read(node), x, alpha));
            applied++;
        }
        if (applied == 0) return next;

        int version = (int)Stats.Num(next["version"], 1);
        next["parentVersion"] = version;
        next["version"] = version + 1;
        var tweaks = next["tweaks"] as J ?? new J();
        tweaks["count"] = (int)Stats.Num(tweaks["count"]) + 1;
        next["tweaks"] = tweaks;
        // Keep non-metric flags such as singleDeck, recompute the metric ones.
        var flags = (next["lowConfidence"] as JsonArray)?.Select(f => f?.ToString() ?? "").Where(f => !StyleModeler.MetricNames.Contains(f)) ?? [];
        next["lowConfidence"] = StyleModeler.Arr(StyleModeler.LowConfidence(metrics).Select(m => m!.ToString()).Concat(flags));
        return next;
    }

    /// <summary>
    /// Exponentially weighted mean and variance (West 1979), d = x - mean:
    ///   mean' = mean + a*d      variance' = (1 - a) * (variance + a*d^2)
    /// The p50 shifts with the mean. Each half-width is rescaled by std'/std (z-based when the old spread was zero),
    /// then widened if needed so the observed value stays inside [p10, p90]. n grows by one.
    /// </summary>
    static Dist Step(Dist d, double x, double a)
    {
        double diff = x - d.Mean;
        double mean = d.Mean + a * diff;
        double variance = (1 - a) * (d.Variance + a * diff * diff);
        double std = Math.Sqrt(variance), old = d.Std;
        double p50 = d.P50 + (mean - d.Mean);
        double low = old > 0 ? (d.P50 - d.P10) * std / old : Z90 * std;
        double high = old > 0 ? (d.P90 - d.P50) * std / old : Z90 * std;
        return new Dist(Stats.R(mean), Stats.R(variance), Stats.R(Math.Min(p50 - low, x)), Stats.R(p50), Stats.R(Math.Max(p50 + high, x)),
            d.N + 1, Stats.Confidence(d.N + 1, mean, std));
    }
}
