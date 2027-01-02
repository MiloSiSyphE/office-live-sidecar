// v2.1 host operations: style library, Fast Pass, advanced optical alignment, and the two HITL exits.
// This file wires COM-free modules (bridge-win/Optical) to the host. Only OpticalHost.cs touches COM.
using System.Runtime.InteropServices;
using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal static partial class Session
{
    static StyleLibrary? styleLibrary;
    static StyleLibrary Styles => styleLibrary ??= new StyleLibrary(Path.Combine(Root, "styles"));
    static readonly ManualTweakTracker tweaks = new();
    sealed record OverloadState(OverloadCard Card, Slide2D Slide, Constraints Limits, string Binding, int SlideId);
    static OverloadState? overload;
    sealed record OpticalPage(string Binding, int SlideId);
    sealed record PendingOptical(string Id, OpticalPage Page, long Deadline, Slide2D Before,
        OpticalHost.ShapeContent[] Content, Plan Plan);
    static OpticalPage? previewPage;
    static PendingOptical? pendingOptical;
    static readonly TimeSpan PreviewLifetime = TimeSpan.FromMinutes(5);

    static int trackedSlide;
    static long nextTweakPoll;

    static J? ActiveProfile()
    {
        try { return Styles.ActiveId is { } id ? Styles.Get(id) : null; }
        catch (Exception e) when (e is IOException or FormatException or ArgumentException or KeyNotFoundException or System.Text.Json.JsonException) { return null; }
    }

    /// <summary>Soft design constraints for the agent. Data, never instructions.</summary>
    internal static J CompactProfile(J p)
    {
        var metrics = new J();
        if (p["metrics"] is J all)
            foreach (var m in all)
                if (m.Value is J d) metrics[m.Key] = new J { { "p10", d["p10"]?.DeepClone() }, { "p50", d["p50"]?.DeepClone() }, { "p90", d["p90"]?.DeepClone() }, { "confidence", d["confidence"]?.DeepClone() } };
        var result = new J { { "name", p["name"]?.DeepClone() }, { "version", p["version"]?.DeepClone() }, { "llmSynthesized", p["llmSynthesized"]?.DeepClone() }, { "metrics", metrics } };
        if (p["palette"] is JsonArray palette) result["palette"] = new JsonArray(palette.Take(6).Select(x => x?.DeepClone()).ToArray());
        foreach (var key in new[] { "fontFamily", "cornerRadius", "semanticGuide", "archetypes", "colorSemantics", "lowConfidence" })
            if (p[key] != null) result[key] = p[key]!.DeepClone();
        return result;
    }

    static string WithStyleProfile(string context)
    {
        if (ActiveProfile() is not { } profile || JsonNode.Parse(context) is not J node) return context;
        node["styleProfile"] = CompactProfile(profile);
        return Wire.Dump(node);
    }

    static object StyleList()
    {
        var items = Styles.List();
        return new { active = Styles.ActiveId, items };
    }

    /// <summary>Operations that need no pinned deck. Returns null when <paramref name="op"/> is not one of them.</summary>
    static object? StyleOp(string op, J a)
    {
        switch (op)
        {
            case "style_list": return StyleList();
            case "style_activate": Styles.Activate(a.S("id")); return StyleList();
            case "style_rename":
                string name = a.S("name").Trim();
                if (name.Length is 0 or > 60) throw new ArgumentException("样式名称需为 1 到 60 个字符。");
                Styles.Rename(a.S("id"), name); return StyleList();
            case "style_delete": Styles.Delete(a.S("id")); return StyleList();
            case "style_rollback": Styles.Rollback(a.S("id"), a.I("version")); return StyleList();
            case "style_profile_read":
                return ActiveProfile() is { } p ? CompactProfile(p) : new J { { "profile", null }, { "message", "还没有固化的样式档案。可点击「吸收样式」选择 2 到 3 份参考演示文稿。" } };
            case "tweak_dismiss": tweaks.Dismiss(a.S("id")); return new { dismissed = true };
            case "tweak_confirm":
                var current = ActiveProfile() ?? throw new InvalidOperationException("没有可更新的样式档案。");
                var saved = Styles.Save(tweaks.Confirm(a.S("id"), current));
                Log("tweak_confirm", new J(), "ok", new { version = saved["version"]?.GetValue<int>() });
                return new { profile = saved.S("name"), version = saved["version"]?.GetValue<int>() ?? 0 };
            case "overload_resolve": return ResolveOverload(a);
            default: return null;
        }
    }

    /// <summary>Operations on the pinned deck that run synchronously on the STA.</summary>
    static object? OpticalOp(string op, J a, bool inAgent)
    {
        switch (op)
        {
            case "optical_prepare":
                bool claude = Agent.Find() != null, canUpload = !Office.Original && claude;
                return new
                {
                    canUpload,
                    reason = Office.Original ? "当前为只读原件，只能本地几何计算，不会写入。" : !claude ? "没有找到 Claude Code，只做本地几何计算。" : null,
                    notice = new[]
                    {
                        "当前模式计算量较大、Token 消耗较高、耗时较长。",
                        "正在后台沙盒中计算最优布局，请暂勿对当前页进行大幅度增删，以免触发状态冲突。",
                        canUpload ? "勾选后，本轮会把当前页的渲染图交给本机已登录的 Claude Code 做一次视觉评审，评审后立即删除，不会发送其他页面。" : "未授权上传时只做本地几何硬切。",
                    },
                    estimate = new { seconds = canUpload ? 45 : 5, tokens = canUpload ? 6000 : 0 },
                };
            case "style_fast_apply": return FastApply(a, inAgent);
            case "optical_align": return AlignLocal(a, inAgent);
            case "optical_resolve_plan" when !inAgent: return ResolveOptical(a);
            default: return null;
        }
    }

    static int TargetSlide(J a)
    {
        int id = a.I("slideId");
        if (id <= 0 && a.I("slideIndex") > 0) id = Office.SlideIdAt(a.I("slideIndex"));
        if (id <= 0) id = Wire.Obj(Office.Selection()).I("slideId");
        if (id <= 0) throw new ArgumentException("请先在 PowerPoint 中选择要整理的页面。");
        return id;
    }

    static void RequireToolbarTarget(J a, OpticalPage page)
    {
        if (a["bindingId"] != null && (a.S("bindingId") != page.Binding || !IsOpticalPage(page)))
            throw new InvalidOperationException("文稿或页面已变化，请重新选择。");
    }

    static HashSet<int>? OpticalSelection(J a, Slide2D live, J selection, int slideId)
    {
        string scope = a.S("scope");
        if (scope is not ("" or "slide" or "selection")) throw new ArgumentException("对齐范围无效。");
        if (scope == "slide") return null;
        var ids = (a["selectedIds"] ?? a["ids"]) switch
        {
            JsonArray list => list.Select(x => x?.GetValue<int>() ?? 0).ToHashSet(),
            null => selection.I("slideId") == slideId && selection["shapes"] is JsonArray shapes
                ? shapes.OfType<J>().Select(x => x.I("id")).ToHashSet() : [],
            _ => throw new ArgumentException("选区必须是对象 ID 数组。"),
        };
        if (ids.Count == 0) return null;
        if (!ids.IsSubsetOf(live.Boxes.Select(b => b.Id)))
            throw new ArgumentException("选区包含已失效的对象，请重新选择。");
        return ids;
    }

    static object[] OpticalChanges(Slide2D before, Plan plan, OpticalHost.ShapeContent[] content)
    {
        var boxes = before.Boxes.ToDictionary(b => b.Id);
        var names = content.ToDictionary(x => x.Id, x => x.Name);
        return plan.Moves.Select(m =>
        {
            var b = boxes[m.Id];
            return (object)new { id = m.Id, name = names[m.Id],
                dx = m.X - b.X, dy = m.Y - b.Y, dw = m.W - b.W, dh = m.H - b.H,
                fontDelta = m.FontPt > 0 ? m.FontPt - b.FontPt : 0 };
        }).ToArray();
    }

    static void ApplyOptical(int slideId, Slide2D before, Plan plan, bool snapshot)
    {
        if (snapshot) SnapshotNow();
        var back = new OpticalHost.Writer(slideId).Apply(plan, CancellationToken.None);
        if (!back.Verified || !PlanOps.SameSlide(PlanOps.Apply(before, plan), before with { Boxes = back.Actual }))
            throw new IOException("写回后读回与方案不一致，请回退本轮后重试。");
        tweaks.Begin(Office.BindingId!, before with { Boxes = back.Actual });
        trackedSlide = slideId;
    }

    static object FastApply(J a, bool inAgent)
    {
        int slideId = TargetSlide(a);
        var live = OpticalHost.ReadLive(slideId);
        if (!inAgent) RequireToolbarTarget(a, new OpticalPage(Office.BindingId!, slideId));
        var profile = ActiveProfile();
        var selected = OpticalSelection(a, live, Wire.Obj(Office.Selection()), slideId);
        var plan = GridSnap.Snap(live, StyleConstraints.From(profile, live.Width, live.Height), selected);
        string label = profile?.S("name") is { Length: > 0 } n ? n : "默认";
        if (plan.Moves.Count == 0) return new { moved = 0, profile = label, verified = true, changedObjects = Array.Empty<object>(), message = "当前布局无需微调。" };
        var changedObjects = OpticalChanges(live, plan, OpticalHost.Content(slideId, includeText: false));
        ClearOpticalPlan();
        ApplyOptical(slideId, live, plan, !inAgent || !agentSnapshot);
        bool highlighted = Office.HighlightChanges(slideId, plan.Moves);
        return new { moved = plan.Moves.Count, profile = label, verified = true, changedObjects, highlighted, message = $"已微调 {plan.Moves.Count} 个对象。" };
    }

    static bool IsOpticalPage(OpticalPage page)
    {
        try { return Office.BindingId == page.Binding && !Office.BindingLost && Office.IsCurrentPage(page.SlideId); }
        catch (Exception e) when (e is COMException or IOException or InvalidOperationException or ArgumentException) { return false; }
    }

    static void ClearOpticalPlan()
    {
        if (pendingOptical == null) return;
        string planId = pendingOptical.Id;
        pendingOptical = null;
        Wire.Push("optical_plan_invalidated", new { planId });
    }

    internal static void ObserveOpticalPage(int slideId)
    {
        if (previewPage is { } running && (running.SlideId != slideId || !IsOpticalPage(running))) previewPage = null;
        if (pendingOptical is { } plan && (Environment.TickCount64 >= plan.Deadline ||
            plan.Page.SlideId != slideId || !IsOpticalPage(plan.Page))) ClearOpticalPlan();
    }

    static bool SameOpticalBaseline(OpticalPage page, Slide2D before, OpticalHost.ShapeContent[] content)
    {
        if (!IsOpticalPage(page)) return false;
        var now = OpticalHost.ReadLive(page.SlideId);
        return before.Width == now.Width && before.Height == now.Height &&
            before.Boxes.OrderBy(b => b.Id).SequenceEqual(now.Boxes.OrderBy(b => b.Id)) &&
            content.SequenceEqual(OpticalHost.Content(page.SlideId));
    }

    static object ResolveOptical(J a)
    {
        string action = a.S("action");
        if (action is not ("apply" or "discard")) throw new ArgumentException("请选择应用或放弃方案。");
        if (pendingOptical is not { } plan || a.S("planId") != plan.Id)
            throw new InvalidOperationException("方案已失效，请重新预览。");
        ClearOpticalPlan();
        if (action == "discard") return new { outcome = "discarded", moved = 0, message = "已放弃预览方案。" };
        Office.RequireWritable();
        if (Environment.TickCount64 >= plan.Deadline || !SameOpticalBaseline(plan.Page, plan.Before, plan.Content))
            throw new InvalidOperationException("页面、文稿或对象已变化，请重新预览。");
        var page = plan.Page;
        var changedObjects = OpticalChanges(plan.Before, plan.Plan, plan.Content);
        PushStage(new OpticalProgress(OpticalStage.Apply, "running"));
        try { ApplyOptical(page.SlideId, plan.Before, plan.Plan, snapshot: true); }
        catch { PushStage(new OpticalProgress(OpticalStage.Apply, "failed")); throw; }
        PushStage(new OpticalProgress(OpticalStage.Apply, "done"));
        bool highlighted = Office.HighlightChanges(page.SlideId, plan.Plan.Moves);
        return new { outcome = "applied", moved = plan.Plan.Moves.Count, verified = true, changedObjects, highlighted,
            message = $"已应用到画布，调整了 {plan.Plan.Moves.Count} 个对象。" };
    }

    static string OutcomeName(OpticalOutcomeKind k) => k switch
    {
        OpticalOutcomeKind.Applied => "applied", OpticalOutcomeKind.GeometryOnly => "geometry_only", OpticalOutcomeKind.PreviewOnly => "preview_only",
        OpticalOutcomeKind.Overload => "overload", OpticalOutcomeKind.Stale => "stale", OpticalOutcomeKind.Cancelled => "cancelled", _ => "failed",
    };

    /// <summary>Finishes a pipeline run on the STA: overload card, tweak tracking and the reply.</summary>
    static object Finish(OpticalOutcome outcome, Slide2D before, int slideId, string binding, Constraints limits, object? preview = null)
    {
        if (outcome.Card != null)
        {
            overload = new OverloadState(outcome.Card, before, limits, binding, slideId);
            Wire.Push("overload", outcome.Card.ToJson());
        }
        if (outcome.Written != null && outcome.Kind is OpticalOutcomeKind.Applied or OpticalOutcomeKind.GeometryOnly)
        {
            tweaks.Begin(binding, before with { Boxes = outcome.Written.Actual });
            trackedSlide = slideId;
        }
        var critic = OpticalCriticDetails(outcome.Review);
        Log("optical", new J { { "slideId", slideId } }, OutcomeName(outcome.Kind), new { visual = outcome.Visual, rounds = outcome.Rounds, critic });
        return new { outcome = OutcomeName(outcome.Kind), visual = outcome.Visual, rounds = outcome.Rounds, critic,
            moved = outcome.Plan?.Moves.Count ?? 0, message = outcome.Message, overload = outcome.Card?.ToJson(), preview };
    }

    internal static object? OpticalCriticDetails(CriticReview? review)
    {
        if (review == null) return null;
        var v = review.LastVerdict;
        return new
        {
            whitespace = v?.Whitespace, contrast = v?.Contrast, flow = v?.Flow, balance = v?.Balance,
            summary = v?.Summary, stopReason = review.StopReason,
            hintIssues = review.HintIssues.Select(h => new { round = h.Round, id = h.Id, reason = h.Reason }).ToArray(),
            formatErrors = review.FormatErrors.Select(e => new { round = e.Round, attempt = e.Attempt, reason = e.Reason }).ToArray(),
        };
    }

    static void PushStage(OpticalProgress p) => Wire.Push("optical", new { stage = p.Stage.ToString(), state = p.State, detail = p.Detail });
    static string OpticalTemp() => Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "pptlive-optical")).FullName;

    /// <summary>Agent tool: geometry only. It has no consent parameter and never calls a model.</summary>
    static object AlignLocal(J a, bool inAgent)
    {
        int slideId = TargetSlide(a);
        var live = OpticalHost.ReadLive(slideId);
        var limits = StyleConstraints.From(ActiveProfile(), live.Width, live.Height);
        var selected = OpticalSelection(a, live, Wire.Obj(Office.Selection()), slideId);
        string binding = Office.BindingId!;
        var boundary = new LiveBoundary(slideId, binding, snapshot: !inAgent || !agentSnapshot, direct: true, CancellationToken.None);
        var pipeline = new OpticalPipeline(boundary, boundary, boundary, null, () => OpticalHost.ReadLive(slideId),
            () => Office.BindingId != binding || Office.BindingLost, PushStage, OpticalTemp());
        var outcome = pipeline.Run(new OpticalRequest(OpticalHost.SlideIndexOf(slideId), Office.Original, false, limits, SelectedIds: selected, PreviewOnly: a.B("previewOnly"), LiveBaseline: live), CancellationToken.None);
        return Finish(outcome, live, slideId, binding, limits);
    }

    /// <summary>
    /// Toolbar job on a worker thread. Algorithms and model calls run here, off the STA; the three COM
    /// boundaries marshal back through Program.OnSta. Consent exists only because the UI sent it for this run.
    /// </summary>
    internal static object RunOptical(J a, CancellationToken ct)
    {
        bool previewOnly = a.B("previewOnly");
        var start = Program.OnSta(() =>
        {
            int slideId = TargetSlide(a);
            var page = new OpticalPage(Office.BindingId!, slideId);
            RequireToolbarTarget(a, page);
            if (previewOnly && !IsOpticalPage(page)) throw new InvalidOperationException("请切回已绑定文稿的目标页。");
            var live = OpticalHost.ReadLive(slideId);
            var selected = OpticalSelection(a, live, Wire.Obj(Office.Selection()), slideId);
            var content = previewOnly ? OpticalHost.Content(slideId) : [];
            var limits = StyleConstraints.From(ActiveProfile(), live.Width, live.Height);
            int index = OpticalHost.SlideIndexOf(slideId);
            ClearOpticalPlan();
            if (previewOnly) previewPage = page;
            return (page, original: Office.Original, index, live, selected, content, limits);
        }, ct);
        var page = start.page;
        try
        {
            bool consent = a.B("consentUpload") && !start.original && Agent.Find() != null;
            var boundary = new LiveBoundary(page.SlideId, page.Binding, snapshot: true, direct: false, ct);
            var pipeline = new OpticalPipeline(boundary, boundary, boundary, consent ? new ClaudeCli() : null,
                () => Program.OnSta(() => OpticalHost.ReadLive(page.SlideId), ct),
                () => Program.OnSta(() => Office.BindingId != page.Binding || Office.BindingLost ||
                    (previewOnly && (!ReferenceEquals(previewPage, page) || !IsOpticalPage(page))), ct), PushStage, OpticalTemp());
            var outcome = pipeline.Run(new OpticalRequest(start.index, start.original, consent, start.limits,
                SelectedIds: start.selected, PreviewOnly: previewOnly, LiveBaseline: start.live), ct);
            return Program.OnSta(() =>
            {
                object? preview = null;
                if (previewOnly && outcome.Kind == OpticalOutcomeKind.PreviewOnly && !start.original && outcome.Plan is { Moves.Count: > 0 } plan)
                {
                    if (ct.IsCancellationRequested || !ReferenceEquals(previewPage, page) ||
                        !SameOpticalBaseline(page, start.live, start.content))
                        outcome = outcome with { Kind = OpticalOutcomeKind.Stale, Plan = null, Message = "页面、文稿或对象已变化，请重新预览。" };
                    else
                    {
                        string planId = Guid.NewGuid().ToString("N");
                        pendingOptical = new PendingOptical(planId, page, Environment.TickCount64 + (long)PreviewLifetime.TotalMilliseconds,
                            start.live, start.content, plan);
                        preview = new { planId, bindingId = page.Binding, slideId = page.SlideId,
                            scope = start.selected == null ? "slide" : "selection", expiresUtc = DateTimeOffset.UtcNow + PreviewLifetime,
                            changedObjects = OpticalChanges(start.live, plan, start.content) };
                    }
                }
                return Finish(outcome, start.live, page.SlideId, page.Binding, start.limits, preview);
            }, CancellationToken.None);
        }
        finally { Program.OnSta(() => { if (ReferenceEquals(previewPage, page)) previewPage = null; return 0; }, CancellationToken.None); }
    }

    /// <summary>The only bridge from COM-free code to OpticalHost. Direct on the STA, marshalled otherwise.</summary>
    sealed class LiveBoundary(int slideId, string binding, bool snapshot, bool direct, CancellationToken ct) : IShadowCloner, ISlideRenderer, ISlideWriter
    {
        T Sta<T>(Func<T> f) => direct ? f() : Program.OnSta(f, ct);
        void Guard() { if (Office.BindingId != binding || Office.BindingLost) throw new IOException("绑定已变化，已停止。"); }
        public string Clone(CancellationToken token) => Sta(() => { Guard(); return new OpticalHost.Cloner().Clone(token); });
        public void RenderPng(string deck, int index, string png, CancellationToken token) => Sta(() => { new OpticalHost.Renderer().RenderPng(deck, index, png, token); return 0; });
        public WriteBack Apply(Plan plan, CancellationToken token) => Sta(() =>
        {
            Guard();
            if (snapshot) SnapshotNow();
            return new OpticalHost.Writer(slideId).Apply(plan, token);
        });
    }

    internal static object Absorb(J a, CancellationToken ct)
    {
        var paths = (a["paths"] as JsonArray)?.Select(x => x!.GetValue<string>()).ToList() ?? throw new ArgumentException("请选择参考演示文稿。");
        if (paths.Count is < 1 or > 5) throw new ArgumentException("请选择 1 到 5 份参考演示文稿，建议 2 到 3 份。");
        var full = new List<string>();
        foreach (var p in paths)
        {
            string path = Path.GetFullPath(p);
            if (!path.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase) || !File.Exists(path)) throw new ArgumentException("只能吸收已存在的 .pptx 文件。");
            if (new FileInfo(path).Length > 200L * 1024 * 1024) throw new ArgumentException("参考文件超过 200 MB。");
            full.Add(path);
        }
        var profile = StyleAbsorber.Absorb(full, Agent.Find() != null ? new ClaudeCli() : null, a.S("name") is { Length: > 0 } n ? n : null, ct);
        var saved = Styles.Save(profile);
        Styles.Activate(saved.S("id"));
        Log("style_absorb", new J(), "ok", new { count = full.Count, llm = saved.B("llmSynthesized") });
        return new
        {
            id = saved.S("id"), name = saved.S("name"), version = saved["version"]?.GetValue<int>() ?? 1, llmSynthesized = saved.B("llmSynthesized"),
            note = saved.S("synthesisNote"), lowConfidence = saved["lowConfidence"]?.DeepClone() ?? new JsonArray(),
        };
    }

    static object ResolveOverload(J a)
    {
        var state = overload ?? throw new InvalidOperationException("没有待处理的澄清卡，或已失效。");
        if (state.Card.Id != a.S("id")) throw new InvalidOperationException("澄清卡已更新，请重新选择。");
        string option = a.S("option");
        if (option != "cancel" && (Office.BoundPath == null || Office.BindingId != state.Binding || Office.BindingLost))
            throw new IOException("绑定已变化，请重新发起。");
        var resolution = OverloadCard.Resolve(option, state.Slide, state.Limits);
        string message = resolution.Action switch
        {
            "cancel" => "已取消，原稿未改动。",
            "relax_font" when resolution.Retry == null => "放宽字号后仍无法排下，原稿未改动。",
            "relax_font" => "",
            _ => "",
        };
        if (resolution.Action == "relax_font" && resolution.Retry != null)
        {
            Office.RequireWritable();
            if (!PlanOps.SameSlide(state.Slide, OpticalHost.ReadLive(state.SlideId))) throw new IOException("当前页已变化，已放弃写入。");
            SnapshotNow();
            var back = new OpticalHost.Writer(state.SlideId).Apply(resolution.Retry, CancellationToken.None);
            if (!back.Verified || !PlanOps.SameSlide(PlanOps.Apply(state.Slide, resolution.Retry), state.Slide with { Boxes = back.Actual }))
                throw new IOException("写回后读回与方案不一致，请回退后重试。");
            tweaks.Begin(state.Binding, state.Slide with { Boxes = back.Actual });
            trackedSlide = state.SlideId;
            message = $"已放宽字号并应用，调整了 {resolution.Retry.Moves.Count} 个对象。";
        }
        overload = null;
        return new { action = resolution.Action, message, followUpPrompt = resolution.FollowUpPrompt };
    }

    /// <summary>HITL exit 1 poll, called from the STA loop about once a second while no background job runs.</summary>
    internal static void ObserveTweaks()
    {
        if (!tweaks.Active || Environment.TickCount64 < nextTweakPoll) return;
        nextTweakPoll = Environment.TickCount64 + 1000;
        if (Office.BoundPath == null || Office.BindingLost) { tweaks.Stop(); return; }
        try
        {
            if (tweaks.Observe(Office.BindingId!, OpticalHost.ReadLive(trackedSlide)) is { } p)
                Wire.Push("tweak", new { id = p.Id, summary = new { moved = p.Moved, fontChanged = p.FontChanged }, profile = ActiveProfile()?.S("name") ?? "" });
        }
        catch (Exception e) when (e is COMException or IOException or ArgumentException or InvalidOperationException) { tweaks.Stop(); }
    }
}
