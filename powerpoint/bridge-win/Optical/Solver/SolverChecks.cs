using System.Diagnostics;
using System.Text.Json.Nodes;

internal static class SolverChecks
{
    public static int Run()
    {
        int n = 0;
        void Check(bool ok, string what) { if (!ok) throw new Exception($"solver check failed: {what}"); n++; }
        var slide = new Slide2D(720, 405, []);
        var limits = Constraints.Default(720, 405) with { MinFontPt = 12, MinGap = 6 };
        bool OnGrid(double v, double cell) => Math.Abs(v / cell - Math.Round(v / cell)) < 1e-6;

        // ---- Fast Pass ----
        var rough = new Slide2D(720, 405, [
            new ShapeBox(1, "title", 41, 29, 301, 52, 28, 20),
            new ShapeBox(2, "body", 47, 101, 297, 143, 18, 80),
            new ShapeBox(3, "chart", 383, 98, 290, 171, 0, 0),
            new ShapeBox(4, "text", 100, 300, 120, 30, 14, 10, Locked: true),
            new ShapeBox(5, "picture", 0, 0, 720, 405, 0, 0)]);
        var snap = GridSnap.Snap(rough, limits);
        var snapped = PlanOps.Apply(rough, snap);
        Check(snap.Moves.Count > 0, "rough shapes move");
        foreach (var m in snap.Moves)
        {
            var b = rough.Boxes.Single(b => b.Id == m.Id);
            Check(m.W == b.W && m.H == b.H, "fast pass keeps size");
            Check(m.FontPt == 0, "fast pass never changes fonts");
            Check(m.X >= limits.MarginLeft - 1e-6 && m.Y >= limits.MarginTop - 1e-6 && m.X + m.W <= 720 - limits.MarginRight + 1e-6 && m.Y + m.H <= 405 - limits.MarginBottom + 1e-6, "inside safe area");
        }
        Check(snap.Moves.All(m => m.Id is not (4 or 5)), "locked shape and backdrop are untouched");
        Check(GridSnap.Snap(snapped, limits).Moves.Count == 0, "snap is idempotent");
        Check(GridSnap.Snap(rough, limits).Moves.SequenceEqual(snap.Moves), "snap is deterministic");
        Check(Verifier.Check(snapped, limits, 10).All(v => v.Type != "overlap"), "snap creates no overlap");
        var close = new Slide2D(720, 405, [new ShapeBox(1, "text", 40, 100, 149, 60, 14, 5), new ShapeBox(2, "text", 189.5, 100, 140, 60, 14, 5)]);
        Check(Verifier.Check(PlanOps.Apply(close, GridSnap.Snap(close, limits)), limits, 10).All(v => v.Type != "overlap"), "rounding overlap is repaired");
        var cards = new Slide2D(960, 540, [
            new ShapeBox(10, "shape", 111, 80, 30, 21),
            new ShapeBox(20, "shape", 107, 113, 36, 19, 13, 2),
            new ShapeBox(30, "shape", 491, 335, 27, 17)]);
        var fine = Constraints.Default(960, 540);
        HashSet<int> pick = [20, 30];
        var finePlan = GridSnap.Snap(cards, fine, pick);
        var aligned = PlanOps.Apply(cards, finePlan);
        Check(aligned.Boxes[0] == cards.Boxes[0] && finePlan.Moves.All(m => pick.Contains(m.Id)), "unselected anchor remains stationary");
        Check(aligned.Boxes[1].X == 108 && aligned.Boxes[1].W == 36 && aligned.Boxes[1].H == 19 && aligned.Boxes[1].FontPt == 13,
            "locked centerline takes priority over the fine grid without distorting the small card");
        Check(OnGrid(aligned.Boxes[2].X, 8) && OnGrid(aligned.Boxes[2].Y, 8) && aligned.Boxes[2] != cards.Boxes[2], "isolated shape snaps to the 8 pt baseline at 960×540");
        Check(GridSnap.Snap(aligned, fine, pick).Moves.Count == 0, "scoped pass is idempotent");
        var corner = new Slide2D(960, 540, [new ShapeBox(1, "shape", 46, 30, 50, 30)]);
        var cornerBox = PlanOps.Apply(corner, GridSnap.Snap(corner, fine)).Boxes[0];
        Check(cornerBox.X >= fine.MarginLeft && cornerBox.Y >= fine.MarginTop, "a nearby corner can enter both safe margins");
        var rnd = new Random(7);
        var many = new Slide2D(720, 405, Enumerable.Range(1, 300).Select(i => new ShapeBox(i, "shape", rnd.Next(36, 600), rnd.Next(24, 330), rnd.Next(20, 90), rnd.Next(10, 50))).ToList());
        var clock = Stopwatch.StartNew();
        GridSnap.Snap(many, limits);
        Check(clock.ElapsedMilliseconds < 500, "300 shapes snap quickly");

        var messyCards = new Slide2D(960, 540, [
            new ShapeBox(1, "title", 52, 36, 640, 42, 18, 22),
            new ShapeBox(2, "text", 55, 109, 200, 50, 14, 26),
            new ShapeBox(3, "text", 288, 124, 200, 50, 14, 24),
            new ShapeBox(4, "text", 515, 113, 200, 50, 14, 18),
            new ShapeBox(5, "text", 57, 483, 640, 22, 11, 35)]);
        HashSet<int> kpis = [2, 3, 4];
        var cardPlan = GridSnap.Snap(messyCards, fine, kpis);
        var cardRows = PlanOps.Apply(messyCards, cardPlan);
        Check(cardPlan.Moves.Count > 0 && cardRows.Boxes.Where(x => kpis.Contains(x.Id)).Select(x => x.Y).Distinct().Count() == 1,
            "three business cards with 4 to 15 pt offsets share one row");
        Check(cardRows.Boxes.Zip(messyCards.Boxes).All(p => kpis.Contains(p.First.Id)
            ? (p.First with { X = p.Second.X, Y = p.Second.Y }) == p.Second : p.First == p.Second), "snap only moves selected card positions");
        Check(Verifier.Check(cardRows, fine, 10).Count == 0 && GridSnap.Snap(cardRows, fine, kpis).Moves.Count == 0,
            $"successful KPI snap is safe and strictly idempotent: {string.Join(",", cardPlan.Moves)}; {string.Join(",", Verifier.Check(cardRows, fine, 10))}; {string.Join(",", GridSnap.Snap(cardRows, fine, kpis).Moves)}");

        var business = new Slide2D(960, 540, [
            new ShapeBox(1, "title", 52, 36, 825, 31, 18, 32),
            new ShapeBox(2, "body", 52, 71, 825, 26, 12, 80),
            new ShapeBox(3, "text", 52, 111, 250, 62, 14, 65),
            new ShapeBox(4, "text", 320, 108, 250, 62, 13, 74),
            new ShapeBox(5, "text", 588, 111, 250, 62, 13, 72),
            new ShapeBox(6, "chart", 52, 190, 520, 269),
            new ShapeBox(7, "text", 590, 186, 260, 75, 12, 105),
            new ShapeBox(8, "text", 590, 252, 260, 94, 12, 109),
            new ShapeBox(9, "text", 52, 480, 798, 26, 11, 105)]);
        var commercial = StyleConstraints.From(new JsonObject(), 960, 540);
        var deep = LayoutSolver.Solve(business, commercial, new SolverOptions());
        var afterBusiness = PlanOps.Apply(business, deep.Plan);
        Check(deep.Solved && Verifier.Check(afterBusiness, commercial, 10).Count == 0 &&
            afterBusiness.Boxes.Zip(business.Boxes).All(pair => pair.First.FontPt <= pair.Second.FontPt),
            "nine-object business slide with chart, KPI row, stacked callouts and 11 pt footer fits without enlarging text");
        Check(afterBusiness.Boxes.Skip(2).Take(3).Select(x => x.Y).SequenceEqual([111, 108, 111]) &&
            afterBusiness.Boxes[6].X == afterBusiness.Boxes[7].X, "overlap repair preserves the KPI row and the callout column");
        var reviewed = LayoutSolver.Solve(afterBusiness, commercial, new SolverOptions(), [
            new CriticHint(4, 0, 9, 0, 0, 1.25), new CriticHint(7, 12, 0, 0, 0, 1.25),
            new CriticHint(9, 0, 0, 0, 0, 1.25)]);
        Check(reviewed.Solved && reviewed.Plan.Moves.Count == 0 && reviewed.DroppedHints.Count(h => h.Reason == "alignment") == 2,
            "critic cannot degrade KPI or callout alignment or enlarge footer text");
        var messyBusiness = new Slide2D(960, 540, [
            new ShapeBox(6, "chart", 52, 178, 520, 304, Locked: true),
            new ShapeBox(8, "text", 590, 192, 294, 186, 16, 120) { TextLineCount = 7, TextMinHeight = 151, TextMinWidth = 294 },
            new ShapeBox(9, "text", 750, 406, 152, 48, 14, 25)]);
        var unsafePlan = new Plan([new Move(8, 590, 192, 294, 29.28, 0), new Move(9, 278.31, 406, 152, 48, 0)]);
        var unsafeViolations = Verifier.Check(PlanOps.Apply(messyBusiness, unsafePlan), commercial, 10);
        Check(unsafeViolations.Any(v => v.Type == "overflow" && v.Ids.SequenceEqual([8])) &&
            unsafeViolations.Any(v => v.Type == "overlap" && v.Ids.SequenceEqual([6, 9])),
            "verification detects text collapse and a card fully inside the chart rectangle");
        var guarded = LayoutSolver.Solve(messyBusiness, commercial, new SolverOptions(), [
            new CriticHint(8, 0, 0, 0, -156.72, 1), new CriticHint(9, -471.69, 0, 0, 0, 1), new CriticHint(8, 0, 0, -150, 0, 1)]);
        Check(guarded.Solved && guarded.Plan.Moves.Count == 0 && guarded.DroppedHints.Count == 3,
            "critic cannot collapse the body text, narrow the measured text box, or move the card into the chart");
        var containedCard = PlanOps.Apply(messyBusiness, new Plan([unsafePlan.Moves[1]]));
        var repaired = LayoutSolver.Solve(containedCard, commercial, new SolverOptions());
        var layout = PlanOps.Apply(containedCard, repaired.Plan);
        Check(repaired.Solved && repaired.Plan.Moves.Any(m => m.Id == 9) && Verifier.Check(layout, commercial, 10).Count == 0 &&
            Verifier.Separation(layout.Boxes[0], layout.Boxes[2]) >= 0 && layout.Boxes[1].H >= 151,
            "geometry solve moves the card outside the fixed chart and keeps the text at its measured height");
        var insidePicture = containedCard with { Boxes = [containedCard.Boxes[0] with { Kind = "picture" }, containedCard.Boxes[2]] };
        Check(Verifier.Check(insidePicture, commercial, 10).Any(v => v.Type == "overlap"), "a picture occupying only part of the slide blocks contained objects");
        var narrowText = messyBusiness.Boxes[1] with { W = 12, H = 29.28, TextMinHeight = 0, TextMinWidth = 0, TextChars = 7 };
        Check(Verifier.NeededWidth(narrowText) > narrowText.W && Verifier.NeededHeight(narrowText, commercial.LineSpacing) > narrowText.H,
            "offline text checks enforce a usable width and explicit line breaks");
        var denseBusiness = business with { Boxes = Enumerable.Range(1, 14).Select(id =>
            new ShapeBox(id, "text", 52, 36 + id * 14, 600, 30, 14, 528)).ToArray() };
        var denseBreaker = LayoutSolver.Solve(denseBusiness, commercial, new SolverOptions());
        Check(!denseBreaker.Solved && denseBreaker.Iterations == 0 && denseBreaker.Plan.Moves.Count == 0,
            "14 boxes with 7,392 characters still overload before any writes");

        // ---- Verifier ----
        var bad = new Slide2D(720, 405, [
            new ShapeBox(1, "text", 10, 100, 200, 30, 14, 10), new ShapeBox(2, "text", 100, 110, 200, 30, 14, 10),
            new ShapeBox(3, "text", 300, 300, 100, 20, 9, 200)]);
        var types = Verifier.Check(bad, limits, 10).Select(v => v.Type).ToHashSet();
        Check(types.IsSupersetOf(["margin", "overlap", "font", "overflow"]), "verifier reports every constraint type");
        Check(Verifier.Check(new Slide2D(720, 405, [new ShapeBox(1, "picture", 0, 0, 720, 405), new ShapeBox(2, "text", 100, 100, 200, 40, 14, 10)]), limits, 10).Count == 0, "backdrop is not an overlap");

        // ---- Solver property test ----
        int solved = 0, tripped = 0;
        for (int seed = 0; seed < 200; seed++)
        {
            var r = new Random(seed);
            int count = r.Next(2, 14);
            var boxes = Enumerable.Range(1, count).Select(i =>
            {
                bool text = r.Next(3) > 0;
                return new ShapeBox(i, text ? "text" : "shape", r.Next(0, 640), r.Next(0, 360), r.Next(60, 300), r.Next(20, 120), text ? r.Next(12, 30) : 0, text ? r.Next(5, 90) : 0, r.Next(12) == 0);
            }).ToList();
            var s = new Slide2D(720, 405, boxes);
            var res = LayoutSolver.Solve(s, limits, new SolverOptions());
            if (res.Solved)
            {
                solved++;
                var after = PlanOps.Apply(s, res.Plan);
                var left = Verifier.Check(after, limits, 10);
                Check(left.Count == 0, $"seed {seed}: solved plan passes verifier ({string.Join(",", left.Select(v => v.Type))})");
                Check(res.Plan.Moves.All(m => !boxes.First(b => b.Id == m.Id).Locked), $"seed {seed}: locked shapes untouched");
                Check(res.Plan.Moves.All(m => m.FontPt == 0 || m.FontPt >= limits.MinFontPt - 1e-6), $"seed {seed}: font floor respected");
            }
            else
            {
                tripped++;
                Check(res.Overload != null && res.Plan.Moves.Count == 0, $"seed {seed}: breaker gives card and empty plan");
                Check(res.Iterations <= new SolverOptions().MaxIterations, $"seed {seed}: iteration budget");
            }
        }
        Check(solved > 50 && tripped > 0, $"property test exercises both outcomes ({solved} solved, {tripped} overload)");

        // ---- Circuit breaker ----
        var dense = new Slide2D(720, 405, Enumerable.Range(1, 24).Select(i => new ShapeBox(i, "text", 40, 30 + i * 10, 300, 30, 18, 80)).ToList());
        var denseLimits = limits with { MinFontPt = 18 };
        var tripResult = LayoutSolver.Solve(dense, denseLimits, new SolverOptions());
        Check(!tripResult.Solved && tripResult.Iterations == 0 && tripResult.Plan.Moves.Count == 0 && tripResult.Overload != null, "necessary-condition breaker trips instantly");
        var stuck = new Slide2D(720, 405, [new ShapeBox(1, "text", 100, 100, 200, 60, 14, 10, true), new ShapeBox(2, "text", 150, 120, 200, 60, 14, 10, true), new ShapeBox(3, "text", 400, 100, 100, 40, 14, 10)]);
        var stuckResult = LayoutSolver.Solve(stuck, limits, new SolverOptions());
        Check(!stuckResult.Solved && stuckResult.Plan.Moves.Count == 0, "an overlap between fixed objects prevents a verified write");
        var wedge = new Slide2D(720, 405, [new ShapeBox(1, "text", 36, 24, 464, 357, 14, 10, true), new ShapeBox(2, "text", 100, 100, 640, 40, 12, 10)]);
        var wedged = LayoutSolver.Solve(wedge, limits, new SolverOptions { NoProgressLimit = 3 });
        Check(!wedged.Solved && wedged.Iterations <= 6 && wedged.Overload != null && wedged.Plan.Moves.Count == 0, "no-progress breaker stops early");

        // ---- Hints ----
        var calm = new Slide2D(720, 405, [new ShapeBox(1, "text", 100, 100, 200, 40, 14, 10), new ShapeBox(2, "text", 400, 100, 200, 40, 14, 10)]);
        var hint = LayoutSolver.Solve(calm, limits with { MinFontPt = 18 }, new SolverOptions(), [new CriticHint(1, 0.25, 0, 0, 0, 1), new CriticHint(2, 0, 400, 0, 0, 1), new CriticHint(99, 1, 1, 0, 0, 1)]);
        Check(hint.Solved && hint.Plan.Moves.Any(m => m.Id == 1 && Math.Abs(m.X - 100.25) < 1e-6 && m.FontPt == 0), "a sub-point nudge leaves the font unchanged at a scale of one");
        Check(hint.DroppedHints.SequenceEqual([new(2, "hard_constraint"), new(99, "unknown_target")]) && !hint.Plan.Moves.Any(m => m.Id == 2), "hard-limit and unknown-target hints have specific reasons");
        var tiny = LayoutSolver.Solve(calm, limits, new SolverOptions(), [new CriticHint(1, 0.001, 0, 0, 0, 1), new CriticHint(2, 0, 0, 0, 0, 1)]);
        Check(tiny.Solved && tiny.Plan.Moves.Count == 0 && tiny.DroppedHints.SequenceEqual([new(1, "below_threshold"), new(2, "no_effect")]), "sub-precision and no-op hints are identified");

        // ---- Overload card ----
        var json = tripResult.Overload!.ToJson();
        var ids = json["options"]!.AsArray().Select(o => o!["id"]!.ToString()).ToArray();
        Check(json["kind"]!.ToString() == "overload" && json["reason"]!.ToString().Length > 0 && json["metrics"]!["boxes"]!.GetValue<int>() == 24, "card json shape");
        Check(ids.First() == "condense" && ids[1] == "split" && ids.Last() == "cancel", "card option order");
        var hopeless = new Slide2D(720, 405, Enumerable.Range(1, 60).Select(i => new ShapeBox(i, "text", 40, 30 + i * 5, 300, 30, 18, 80)).ToList());
        var hopelessCard = LayoutSolver.Solve(hopeless, denseLimits, new SolverOptions()).Overload!;
        Check(hopelessCard.Options.All(o => o.Id != "relax_font"), "relax_font omitted when even the hard floor cannot fit");
        var relaxable = new Slide2D(720, 405, Enumerable.Range(1, 11).Select(i => new ShapeBox(i, "text", 40, 30 + i * 8, 640, 40, 20, 110)).ToList());
        var relaxLimits = limits with { MinFontPt = 20 };
        var relaxResult = LayoutSolver.Solve(relaxable, relaxLimits, new SolverOptions());
        Check(!relaxResult.Solved && relaxResult.Overload!.Options.Any(o => o.Id == "relax_font"), "relax_font offered when a lower floor is feasible");
        var suggested = relaxResult.Overload!.Options.First(o => o.Id == "relax_font").Detail!["suggestedMinFontPt"]!.GetValue<double>();
        Check(suggested >= 10 && suggested < 20, "suggested floor is between the hard floor and the current one");
        var retry = OverloadCard.Resolve("relax_font", relaxable, relaxLimits);
        Check(retry.Retry != null && Verifier.Check(PlanOps.Apply(relaxable, retry.Retry), relaxLimits with { MinFontPt = suggested }, 10).Count == 0, "relax_font resolves to a verified retry plan");

        var split = tripResult.Overload!.Options.First(o => o.Id == "split").Detail!;
        var p1 = split["page1"]!.AsArray().Select(x => x!.GetValue<int>()).ToList(); var p2 = split["page2"]!.AsArray().Select(x => x!.GetValue<int>()).ToList();
        Check(p1.Intersect(p2).Count() == 0 && p1.Concat(p2).Order().SequenceEqual(Enumerable.Range(1, 24)) && p1.Count > 0 && p2.Count > 0, "split is a disjoint cover of text ids");
        var titled = new Slide2D(720, 405, [new ShapeBox(1, "text", 40, 200, 300, 40, 14, 50), new ShapeBox(2, "title", 40, 30, 300, 40, 28, 12), new ShapeBox(3, "text", 40, 100, 300, 40, 14, 50)]);
        var titlePart = OverloadCard.Build(titled, limits, new SolverOptions(), []).Options.First(o => o.Id == "split").Detail!;
        Check(titlePart["page1"]!.AsArray().Any(x => x!.GetValue<int>() == 2), "title stays on page 1");
        var condense = OverloadCard.Resolve("condense", dense, denseLimits);
        Check(condense.FollowUpPrompt!.Contains("#1") && condense.Retry == null, "condense hands a prompt to the agent");
        Check(OverloadCard.Resolve("split", dense, denseLimits).FollowUpPrompt!.Contains("slide_duplicate"), "split hands a prompt to the agent");
        var cancel = OverloadCard.Resolve("cancel", dense, denseLimits);
        Check(cancel.Action == "cancel" && cancel.Retry == null && cancel.FollowUpPrompt == null, "cancel has no side effects");
        try { OverloadCard.Resolve("nope", dense, denseLimits); Check(false, "unknown option"); } catch (ArgumentException) { Check(true, "unknown option rejected"); }
        return n;
    }
}
