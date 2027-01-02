using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal sealed record OverloadOption(string Id, string Label, J? Detail);

internal sealed record OverloadResolution(string Action, Plan? Retry, string? FollowUpPrompt);

/// <summary>HITL exit 2: the structured clarification card shown when the circuit breaker trips.</summary>
internal sealed record OverloadCard(string Id, string Reason, J Metrics, IReadOnlyList<Violation> Violations, IReadOnlyList<OverloadOption> Options)
{
    public J ToJson() => new()
    {
        { "kind", "overload" }, { "id", Id }, { "reason", Reason }, { "metrics", Metrics.DeepClone() },
        { "violations", new JsonArray(Violations.Select(v => (JsonNode)new J { { "type", v.Type }, { "ids", new JsonArray(v.Ids.Select(i => (JsonNode)JsonValue.Create(i)!).ToArray()) } }).ToArray()) },
        { "options", new JsonArray(Options.Select(o => { var j = new J { { "id", o.Id }, { "label", o.Label } }; if (o.Detail != null) j["detail"] = o.Detail.DeepClone(); return (JsonNode)j; }).ToArray()) },
    };

    public static OverloadCard Build(Slide2D slide, Constraints c, SolverOptions o, IReadOnlyList<Violation> remaining)
    {
        double safe = (slide.Width - c.MarginLeft - c.MarginRight) * (slide.Height - c.MarginTop - c.MarginBottom);
        var text = slide.Boxes.Where(b => b.HasText && !Verifier.Immovable(b, slide)).ToList();
        var metrics = new J
        {
            { "boxes", slide.Boxes.Count }, { "textChars", text.Sum(b => b.TextChars) },
            { "requiredArea", Math.Round(LayoutSolver.RequiredArea(slide, c)) }, { "availableArea", Math.Round(safe) }, { "minFontPt", c.MinFontPt },
        };
        var options = new List<OverloadOption> { new("condense", "精简文案保持单页", null), new("split", "拆分为两页", Partition(slide)) };
        if (TrialRelax(slide, c, o) is { } relax)
            options.Add(new OverloadOption("relax_font", "放宽字号重试", new J { { "suggestedMinFontPt", relax.min } }));
        options.Add(new OverloadOption("cancel", "取消", null));
        return new OverloadCard(Guid.NewGuid().ToString("N"),
            "当前页信息密度过高，在保持可读性的前提下无法排出不重叠、不越界的版面。建议精简文字，或拆分为两页。", metrics, remaining, options);
    }

    /// <summary>Highest floor (never below the hard floor) at which the slide becomes solvable, or null.</summary>
    static (double min, Plan plan)? TrialRelax(Slide2D slide, Constraints c, SolverOptions o)
    {
        for (double f = Math.Floor(c.MinFontPt) - 1; f >= o.HardMinFontPt - 1e-9; f--)
        {
            var r = LayoutSolver.Core(slide, c with { MinFontPt = f }, o, null, buildCard: false);
            if (r.Solved) return (f, r.Plan);
        }
        return null;
    }

    /// <summary>Reading-order split balanced by text amount. Title-like shapes stay on page 1.</summary>
    static J Partition(Slide2D slide)
    {
        var text = slide.Boxes.Where(b => b.HasText && !Verifier.Immovable(b, slide)).OrderBy(b => b.Y).ThenBy(b => b.X).ThenBy(b => b.Id).ToList();
        var page1 = new List<int>(); var page2 = new List<int>();
        int total = text.Sum(b => b.TextChars), seen = 0;
        foreach (var b in text)
        {
            bool first = b.Kind == "title" || page1.Count == 0 || seen * 2 < total;
            (first ? page1 : page2).Add(b.Id);
            seen += b.TextChars;
        }
        if (page2.Count == 0 && page1.Count > 1) { page2.Add(page1[^1]); page1.RemoveAt(page1.Count - 1); }
        JsonArray Ids(List<int> ids) => new(ids.Select(i => (JsonNode)JsonValue.Create(i)!).ToArray());
        return new J { { "page1", Ids(page1) }, { "page2", Ids(page2) } };
    }

    public static OverloadResolution Resolve(string optionId, Slide2D slide, Constraints limits)
    {
        var o = new SolverOptions();
        switch (optionId)
        {
            case "cancel": return new OverloadResolution("cancel", null, null);
            case "relax_font":
                var trial = TrialRelax(slide, limits, o);
                return new OverloadResolution("relax_font", trial?.plan, trial == null ? null : $"字号下限已放宽到 {trial.Value.min:0} pt，请按方案复核。");
            case "condense":
                var ids = string.Join("、", slide.Boxes.Where(b => b.HasText).Select(b => "#" + b.Id));
                return new OverloadResolution("condense", null,
                    $"当前页信息密度过高。请精简文案并保持单页，涉及文本对象 {ids}，字号不得低于 {limits.MinFontPt:0} pt，不要删减事实数据。完成后用 optical_align 复核。");
            case "split":
                var part = Partition(slide);
                return new OverloadResolution("split", null,
                    $"当前页信息密度过高。请拆分为两页：第一页保留对象 {Join(part["page1"])}，第二页放入对象 {Join(part["page2"])}。先用 slide_duplicate 复制本页，再在两页各自删除对方的对象，完成后分别用 optical_align 复核。");
            default: throw new ArgumentException("未知的选项：" + optionId);
        }
        static string Join(JsonNode? a) => string.Join("、", a!.AsArray().Select(i => "#" + i));
    }
}
