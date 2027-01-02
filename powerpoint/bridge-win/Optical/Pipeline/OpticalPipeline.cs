using J = System.Text.Json.Nodes.JsonObject;

internal enum OpticalOutcomeKind { Applied, GeometryOnly, PreviewOnly, Overload, Stale, Cancelled, Failed }

/// <param name="Plan">Final suggested state (kept for HITL exit 1). Null when nothing was solved.</param>
/// <param name="Visual">reviewed | partial:hints_unsatisfied | skipped:&lt;reason&gt;</param>
internal sealed record OpticalOutcome(OpticalOutcomeKind Kind, string Visual, Plan? Plan, OverloadCard? Card, int Rounds,
    string Message, WriteBack? Written = null, CriticReview? Review = null);

internal sealed record CriticReview(CriticVerdict? LastVerdict, string StopReason, IReadOnlyList<CriticRoundIssue> HintIssues,
    IReadOnlyList<CriticFormatIssue> FormatErrors);
internal sealed record CriticRoundIssue(int Round, int? Id, string Reason);
internal sealed record CriticFormatIssue(int Round, int Attempt, string Reason);

internal sealed record OpticalRequest(int SlideIndex, bool OriginalReadOnly, bool ConsentUpload, Constraints? Constraints = null, int MaxCriticRounds = 3,
    IReadOnlySet<int>? SelectedIds = null, bool PreviewOnly = false, Slide2D? LiveBaseline = null);

/// <summary>
/// Deep Pass orchestration: shadow clone -> geometry solve -> visual review -> one-shot apply.
/// Everything here is COM-free. COM is reached only through the injected boundary interfaces.
/// Hard rules: overload and every non-apply outcome write NOTHING to the pinned deck; the upload of a
/// render needs this turn's explicit consent; each round deletes its temporary render directory.
/// </summary>
internal sealed class OpticalPipeline(
    IShadowCloner cloner, ISlideRenderer renderer, ISlideWriter writer, ILlmClient? llm,
    Func<Slide2D> readLive, Func<bool> isStale, Action<OpticalProgress> progress, string tempRoot)
{
    void Step(OpticalStage s, string state, string detail = "") => progress(new OpticalProgress(s, state, detail));

    public OpticalOutcome Run(OpticalRequest req, CancellationToken ct)
    {
        string? shadow = null;
        int rounds = 0;
        CriticReview? review = null;
        OpticalStage stage = OpticalStage.ShadowClone;
        try
        {
            Step(stage, "running");
            shadow = cloner.Clone(ct);
            var original = ShadowDeck.ReadSlide(shadow, req.SlideIndex);
            if (req.LiveBaseline is { } live)
            {
                // OOXML text can inherit size from a layout, master or theme. Use
                // the captured Office sizes and compare that live baseline again at apply.
                if (!PlanOps.SameSlide(original, live, compareFonts: false))
                    return StaleAt(stage);
                original = live;
            }
            original = PlanOps.LockOutside(original, req.SelectedIds);
            Step(stage, "done");
            ct.ThrowIfCancellationRequested();

            stage = OpticalStage.GeometrySolve;
            Step(stage, "running");
            var limits = req.Constraints ?? Constraints.Default(original.Width, original.Height);
            var options = new SolverOptions();
            var solved = LayoutSolver.Solve(original, limits, options);
            if (!solved.Solved)
            {
                // HITL exit 2: circuit breaker. Nothing has been or will be written to the pinned deck.
                Step(stage, "failed", "overload");
                Step(OpticalStage.VisualReview, "skipped", "overload");
                Step(OpticalStage.Apply, "skipped", "overload");
                return new OpticalOutcome(OpticalOutcomeKind.Overload, "skipped:overload", null, solved.Overload, 0, "信息密度过高，已停止，原稿未改动。");
            }
            var plan = solved.Plan;
            Step(stage, "done", $"{plan.Moves.Count} moves");
            ct.ThrowIfCancellationRequested();

            stage = OpticalStage.VisualReview;
            string visual = VisualSkipReason(req) ?? "reviewed";
            if (visual != "reviewed") Step(stage, "skipped", visual);
            else
            {
                Step(stage, "running");
                (plan, visual) = ReviewLoop(shadow, original, limits, plan, req, ct, ref rounds, ref review);
                Step(stage, visual == "reviewed" || visual.StartsWith("partial:") ? "done" : "skipped", visual);
            }

            if (Verifier.Check(PlanOps.Apply(original, plan), limits, options.HardMinFontPt).Count > 0)
            {
                plan = solved.Plan;
                visual = "partial:hints_unsatisfied";
                if (review != null) review = review with { StopReason = "hard_constraints" };
            }

            stage = OpticalStage.Apply;
            if (req.OriginalReadOnly)
            {
                Step(stage, "skipped", "read_only_original");
                return new OpticalOutcome(OpticalOutcomeKind.PreviewOnly, visual, plan, null, rounds, "原件只读：已计算几何方案但未写入。", Review: review);
            }
            Step(stage, "running");
            ct.ThrowIfCancellationRequested();
            if (isStale()) return StaleAt(stage, visual, plan);
            var liveBeforeWrite = PlanOps.LockOutside(readLive(), req.SelectedIds);
            if (!PlanOps.SameSlide(original, liveBeforeWrite) ||
                Verifier.Check(PlanOps.Apply(liveBeforeWrite, plan), limits, options.HardMinFontPt).Count > 0)
                return StaleAt(stage, visual, plan);
            if (req.PreviewOnly)
            {
                Step(stage, "skipped", "preview");
                return new OpticalOutcome(OpticalOutcomeKind.PreviewOnly, visual, plan, null, rounds,
                    plan.Moves.Count == 0 ? "当前布局无需调整。" : "方案已就绪，等待确认。", Review: review);
            }
            var written = writer.Apply(plan, ct);
            var expected = PlanOps.Apply(original, plan);
            if (!written.Verified || !PlanOps.SameSlide(expected, new Slide2D(original.Width, original.Height, written.Actual)))
            {
                Step(stage, "failed", "readback");
                return new OpticalOutcome(OpticalOutcomeKind.Failed, visual, plan, null, rounds, "写回后读回与方案不一致：" + written.Detail, written, review);
            }
            Step(stage, "done");
            var kind = visual == "reviewed" || visual.StartsWith("partial") ? OpticalOutcomeKind.Applied : OpticalOutcomeKind.GeometryOnly;
            var message = visual.StartsWith("partial") ? "已应用通过几何校验的方案，视觉评审未达标。"
                : kind == OpticalOutcomeKind.Applied ? "已应用。" : "已按几何规则应用，未完成视觉评审。";
            return new OpticalOutcome(kind, visual, plan, null, rounds, message, written, review);
        }
        catch (OperationCanceledException)
        {
            Step(stage, "failed", "cancelled");
            return new OpticalOutcome(OpticalOutcomeKind.Cancelled, "skipped:cancelled", null, null, rounds, "已取消，原稿未改动。",
                Review: review == null ? null : review with { StopReason = "cancelled" });
        }
        catch (Exception e) when (e is IOException or InvalidOperationException or ArgumentException or FormatException or UnauthorizedAccessException)
        {
            Step(stage, "failed", e.GetType().Name);
            return new OpticalOutcome(OpticalOutcomeKind.Failed, "skipped:error", null, null, rounds, "失败：" + e.Message,
                Review: review == null ? null : review with { StopReason = "error" });
        }
        finally
        {
            if (shadow != null) try { File.Delete(shadow); } catch (IOException) { }
        }

        OpticalOutcome StaleAt(OpticalStage at, string visual = "", Plan? plan = null)
        {
            Step(at, "failed", "stale");
            return new OpticalOutcome(OpticalOutcomeKind.Stale, visual, plan, null, rounds, "演算期间绑定或当前页已变化，已放弃写入。", Review: review);
        }
    }

    string? VisualSkipReason(OpticalRequest req) =>
        req.OriginalReadOnly ? "skipped:read_only_original"
        : !req.ConsentUpload ? "skipped:no_consent"
        : llm is not { Available: true } ? "skipped:llm_unavailable" : null;

    (Plan plan, string visual) ReviewLoop(string shadow, Slide2D original, Constraints limits, Plan plan, OpticalRequest req,
        CancellationToken ct, ref int rounds, ref CriticReview? review)
    {
        const string partial = "partial:hints_unsatisfied";
        var current = PlanOps.Apply(original, plan);
        var rendered = original;
        var issues = new List<CriticRoundIssue>();
        var formatErrors = new List<CriticFormatIssue>();
        void Record(int round, IEnumerable<CriticHintIssue> rejected) =>
            issues.AddRange(rejected.Select(h => new CriticRoundIssue(round, h.Id, h.Reason)));
        while (rounds < req.MaxCriticRounds)
        {
            ct.ThrowIfCancellationRequested();
            rounds++;
            string dir = Path.Combine(tempRoot, "render-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            string png = Path.Combine(dir, "slide.png");
            CriticVerdict verdict;
            int attempt = 1;
            try
            {
                ShadowDeck.ApplyPlan(shadow, req.SlideIndex, PlanOps.Diff(rendered, current));
                rendered = current;
                renderer.RenderPng(shadow, req.SlideIndex, png, ct);
                try { verdict = VlmCritic.Review(llm!, png, current, ct); }
                catch (VlmCritic.CriticFormatException e) when (rounds == 1)
                {
                    formatErrors.Add(new(rounds, attempt, "format_error: " + e.Message));
                    review = new CriticReview(null, "critic_format", issues, formatErrors);
                    ct.ThrowIfCancellationRequested();
                    attempt++;
                    verdict = VlmCritic.Review(llm!, png, current, ct, strictRetry: true);
                }
            }
            catch (VlmCritic.CriticFormatException e)
            {
                formatErrors.Add(new(rounds, attempt, "format_error: " + e.Message));
                review = new CriticReview(review?.LastVerdict, "critic_format", issues, formatErrors);
                return (plan, "skipped:critic_format");
            }
            catch (LlmUnavailableException)
            {
                if (review != null) review = review with { StopReason = "llm_unavailable" };
                return (plan, "skipped:llm_unavailable");
            }
            finally
            {
                try { Directory.Delete(dir, recursive: true); }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
            }

            Record(rounds, verdict.RejectedHints);
            review = new CriticReview(verdict, "passed", issues, formatErrors);
            plan = PlanOps.Diff(original, current);
            if (verdict.Pass) return (plan, "reviewed");
            if (verdict.Hints.Count == 0)
            {
                review = review with { StopReason = verdict.RejectedHints.Count == 0 ? "no_hints" : "no_valid_hints" };
                return (plan, partial);
            }
            if (rounds == req.MaxCriticRounds)
            {
                Record(rounds, verdict.Hints.Select(h => new CriticHintIssue(h.Id, "round_limit")));
                review = review with { StopReason = "round_limit" };
                return (plan, partial);
            }
            var next = LayoutSolver.Core(current, limits, new SolverOptions(), verdict.Hints, buildCard: false, alignmentBaseline: original);
            Record(rounds, next.DroppedHints);
            if (!next.Solved || next.Plan.Moves.Count == 0)
            {
                review = review with { StopReason = next.Solved ? "no_effective_hints" : "hard_constraints" };
                return (plan, partial);
            }
            current = PlanOps.Apply(current, next.Plan);
        }
        return (plan, "skipped:round_limit");
    }
}
