// Offline checks for the Deep Pass pipeline, the critic and the manual-tweak tracker. File-based fakes stand in for
// the three COM boundaries, so the real ShadowDeck / solver / critic code runs end to end without Office.
using System.IO.Compression;
using System.Text;

internal static class OpticalChecks
{
    const string Ns = "xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'";
    const string Pass = """{"whitespace":8,"contrast":8,"flow":8,"balance":8,"hints":[],"summary":"ok"}""";
    const string Fail = """{"whitespace":5,"contrast":8,"flow":6,"balance":8,"pass":true,"hints":[{"id":1,"dx":12,"dy":0,"dw":0,"dh":0,"fontScale":1,"note":"nudge"}],"summary":"crowded"}""";

    sealed record Spec(int Id, double X, double Y, double W, double H, double Font, int Chars, bool Multiline = false);

    static void BuildDeck(string path, params Spec[] shapes)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Add(string name, string text) { using var w = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false)); w.Write(text); }
        const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        Add("[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='xml' ContentType='application/xml'/></Types>");
        Add("ppt/presentation.xml", $"<p:presentation {Ns}><p:sldIdLst><p:sldId id='256' r:id='rId1'/></p:sldIdLst><p:sldSz cx='9144000' cy='5143500'/></p:presentation>");
        Add("ppt/_rels/presentation.xml.rels", $"<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='{rel}slide' Target='slides/slide1.xml'/></Relationships>");
        long E(double pt) => (long)Math.Round(pt * 12700);
        var sp = string.Concat(shapes.Select(s =>
            $"<p:sp><p:nvSpPr><p:cNvPr id='{s.Id}' name='S{s.Id}'/><p:cNvSpPr txBox='1'/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x='{E(s.X)}' y='{E(s.Y)}'/><a:ext cx='{E(s.W)}' cy='{E(s.H)}'/></a:xfrm></p:spPr>"
            + $"<p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz='{(int)(s.Font * 100)}'/><a:t>SECRET{s.Id}</a:t></a:r>"
            + (s.Multiline ? "<a:br/><a:r><a:t>abc</a:t></a:r></a:p><a:p>" : "")
            + $"<a:r><a:t>{new string('x', Math.Max(0, s.Chars - (s.Multiline ? 10 : 7)))}</a:t></a:r></a:p></p:txBody></p:sp>"));
        Add("ppt/slides/slide1.xml", $"<p:sld {Ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id='1' name=''/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{sp}</p:spTree></p:cSld></p:sld>");
    }

    sealed class Harness : IDisposable
    {
        public readonly string Dir = Path.Combine(Path.GetTempPath(), "optical-checks-" + Guid.NewGuid().ToString("N"));
        public string Live => Path.Combine(Dir, "live.pptx");
        public int Clones, Renders, Writes, LlmCalls; public bool Stale; public Func<WriteBack, WriteBack>? Tamper; public Action? DuringReview;
        public List<string> Shadows = new(), Prompts = new(), Stages = new();
        public List<string?> Images = new();
        public List<bool> ImageExistedAtCall = new();
        public List<Slide2D> Rendered = new();
        public Queue<string> Replies = new(); public bool LlmAvailable = true; public Exception? LlmThrows;
        public Harness(params Spec[] shapes) { Directory.CreateDirectory(Dir); BuildDeck(Live, shapes); }
        public byte[] LiveBytes => File.ReadAllBytes(Live);
        public Slide2D LiveSlide => ShadowDeck.ReadSlide(Live, 1);

        sealed class Cloner(Harness h) : IShadowCloner
        {
            public string Clone(CancellationToken ct) { h.Clones++; var p = Path.Combine(h.Dir, "shadow" + h.Clones + ".pptx"); File.Copy(h.Live, p); h.Shadows.Add(p); return p; }
        }
        sealed class Renderer(Harness h) : ISlideRenderer
        {
            public void RenderPng(string deck, int slide, string png, CancellationToken ct)
            {
                h.Renders++;
                h.Rendered.Add(ShadowDeck.ReadSlide(deck, slide));
                File.WriteAllBytes(png, [0x89, 0x50, 0x4E, 0x47]);
            }
        }
        sealed class Writer(Harness h) : ISlideWriter
        {
            public WriteBack Apply(Plan plan, CancellationToken ct)
            {
                h.Writes++; ShadowDeck.ApplyPlan(h.Live, 1, plan);
                var back = new WriteBack(true, h.LiveSlide.Boxes, "fake");
                return h.Tamper?.Invoke(back) ?? back;
            }
        }
        sealed class Llm(Harness h) : ILlmClient
        {
            public bool Available => h.LlmAvailable;
            public string Complete(string system, string prompt, string? imagePath, CancellationToken ct)
            {
                h.LlmCalls++; h.Prompts.Add(system + "\n" + prompt); h.Images.Add(imagePath);
                h.ImageExistedAtCall.Add(imagePath != null && File.Exists(imagePath));
                h.DuringReview?.Invoke();
                if (h.LlmThrows != null) throw h.LlmThrows;
                return h.Replies.Count > 0 ? h.Replies.Dequeue() : Pass;
            }
        }
        public ISlideWriter MakeWriter() => new Writer(this);
        public OpticalPipeline Pipeline(Func<Slide2D>? live = null) => new(new Cloner(this), new Renderer(this), new Writer(this), new Llm(this), live ?? (() => LiveSlide), () => Stale, p => Stages.Add($"{p.Stage}:{p.State}"), Dir);
        public void Dispose() { try { Directory.Delete(Dir, true); } catch (IOException) { } }
        public bool PngLeft => Directory.EnumerateFiles(Dir, "*.png", SearchOption.AllDirectories).Any();
        public bool RenderDirLeft => Directory.EnumerateDirectories(Dir, "render-*").Any();
        public bool ShadowLeft => Shadows.Any(File.Exists);
    }

    // A slide that overlaps and spills past the margins but is solvable.
    static Spec[] Messy() => [new(1, 20, 30, 300, 60, 20, 30), new(2, 150, 50, 300, 60, 20, 30), new(3, 500, 340, 300, 60, 14, 20)];
    static Spec[] Crowded() => Enumerable.Range(1, 60).Select(i => new Spec(i, 40, 30 + i * 5, 300, 30, 18, 80)).ToArray();

    public static int Run()
    {
        int n = 0;
        void Check(bool ok, string what) { if (!ok) throw new Exception("optical check failed: " + what); n++; }
        var limits = Constraints.Default(720, 405) with { MinFontPt = 18, MinGap = 6 };
        var req = new OpticalRequest(1, false, false, limits);
        bool Clean(Slide2D s) => Verifier.Check(s, limits, 10).Count == 0;

        // HITL exit 2: overload writes nothing, renders nothing, uploads nothing, leaves no shadow behind.
        using (var h = new Harness(new Spec(1, 80, 70, 400, 70, 18, 16, Multiline: true)))
        {
            var liveBox = h.LiveSlide.Boxes.Single() with { FontPt = 14, TextChars = PlanOps.CountText("SECRET1\vabc\r\nxxxxxx") };
            var live = h.LiveSlide with { Boxes = [liveBox] };
            var multiline = new OpticalRequest(1, false, false, PreviewOnly: true, LiveBaseline: live);
            var outcome = h.Pipeline(() => live).Run(multiline, CancellationToken.None);
            Check(outcome.Kind == OpticalOutcomeKind.PreviewOnly && h.Writes == 0, "unchanged multiline text and inherited live font can be previewed");
            foreach (ShapeBox[] changed in new ShapeBox[][] {
                [liveBox with { TextChars = liveBox.TextChars + 1 }], [liveBox with { X = liveBox.X + 3 }],
                [liveBox, liveBox with { Id = 2 }], [], [liveBox with { FontPt = 15 }],
                [liveBox with { TextMinHeight = 74 }],
            })
            {
                var stale = h.Pipeline(() => live with { Boxes = changed }).Run(multiline with { PreviewOnly = false }, CancellationToken.None);
                Check(stale.Kind == OpticalOutcomeKind.Stale && h.Writes == 0, "live text, geometry, font and shape membership changes stop writes");
            }
        }

        using (var h = new Harness(Crowded()))
        {
            var before = h.LiveBytes;
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.Overload && o.Card != null && o.Plan == null, "overload outcome carries a card");
            Check(h.Writes == 0 && h.Renders == 0 && h.LlmCalls == 0 && h.LiveBytes.SequenceEqual(before), "overload: zero writes, no render, no upload, original untouched");
            Check(!h.ShadowLeft && h.Stages.Contains("Apply:skipped"), "overload: shadow removed and Apply skipped");
        }

        // No consent: local geometry only.
        using (var h = new Harness(Messy()))
        {
            var o = h.Pipeline().Run(req, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.GeometryOnly && o.Visual == "skipped:no_consent", "no consent degrades to geometry-only");
            Check(h.LlmCalls == 0 && h.Renders == 0 && h.Writes == 1, "no consent: nothing rendered or sent, one batch write");
            Check(Clean(h.LiveSlide) && h.LiveBytes.Length > 0 && Encoding.UTF8.GetString(ReadEntry(h.Live, "ppt/slides/slide1.xml")).Contains("SECRET1"), "geometry applied and slide text intact");
            Check(!h.ShadowLeft && h.Stages.IndexOf("ShadowClone:done") < h.Stages.IndexOf("GeometrySolve:done") && h.Stages.Contains("VisualReview:skipped") && h.Stages.Last() == "Apply:done", "four stages reported in order");
        }

        using (var h = new Harness(new Spec(1, 50, 50, 120, 58, 20, 10), new Spec(2, 150, 50, 120, 58, 20, 10)))
        {
            var before = h.LiveBytes;
            var o = h.Pipeline().Run(req with { PreviewOnly = true, SelectedIds = new HashSet<int> { 2 }, ConsentUpload = true }, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.PreviewOnly && o.Plan is { Moves.Count: > 0 } && o.Plan.Moves.All(m => m.Id == 2),
                $"preview keeps unselected shapes locked while solving around them ({o.Kind}: {o.Message}; {string.Join(",", o.Plan?.Moves ?? [])})");
            Check(o.Review?.LastVerdict != null && h.LlmCalls > 0 && h.Renders > 0, "consented preview retains visual scores");
            Check(h.Writes == 0 && h.LiveBytes.SequenceEqual(before) && !h.ShadowLeft && !h.PngLeft,
                "writable preview leaves the live deck byte-for-byte unchanged and cleans up temporary files");
        }

        // Consent + passing critic: PNG reviewed once, deleted, and the prompt carries no slide text.
        using (var h = new Harness(Messy()))
        {
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.Applied && o.Visual == "reviewed" && o.Rounds == 1, "consented review applies");
            Check(h.Renders == 1 && h.LlmCalls == 1 && h.ImageExistedAtCall.All(x => x), "single render handed to the critic");
            Check(!h.PngLeft, "temporary PNG deleted after review");
            Check(h.Prompts.All(p => !p.Contains("SECRET") && !p.Contains(h.Dir)) || h.Prompts.All(p => !p.Contains("SECRET")), "critic prompt carries no slide text");
            Check(o.Plan!.Moves.Count > 0, "suggested state kept for HITL exit 1");
        }

        using (var h = new Harness(Messy()))
        {
            h.LlmThrows = new LlmEmptyReplyException();
            h.DuringReview = () => { if (h.LlmCalls == 2) h.LlmThrows = null; };
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Visual == "reviewed" && o.Rounds == 1 && h.Renders == 1 && h.LlmCalls == 2 &&
                h.Images.Distinct().Count() == 1 && h.ImageExistedAtCall.All(x => x), "format retry reuses the same render in the first round");
            Check(!h.Prompts[0].Contains("exactly one JSON object") && h.Prompts[1].Contains("exactly one JSON object") &&
                o.Review?.FormatErrors.SequenceEqual([new(1, 1, "format_error: no_text")]) == true,
                "strict retry records the sanitized reason after recovery");
            Check(!h.PngLeft && !h.RenderDirLeft, "retry success removes render directory");
        }
        using (var h = new Harness(Messy()))
        {
            h.Replies.Enqueue("SECRET slide text");
            h.Replies.Enqueue("{SECRET malformed}");
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.GeometryOnly && o.Visual == "skipped:critic_format" && h.Renders == 1 && h.LlmCalls == 2 &&
                !h.PngLeft && !h.RenderDirLeft && o.Review is { LastVerdict: null, StopReason: "critic_format" },
                "first-round format failures stop after one retry and remove the render directory");
            var details = System.Text.Json.JsonSerializer.Serialize(o.Review?.FormatErrors);
            Check(details.Contains("format_error: no_json_object") && details.Contains("format_error: malformed_json") &&
                !details.Contains("SECRET") && !details.Contains("slide.png"), "diagnostics include short reasons only");
        }
        using (var h = new Harness(Messy()))
        {
            h.Replies.Enqueue(Fail);
            h.Replies.Enqueue("{}");
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Visual == "skipped:critic_format" && o.Rounds == 2 && h.LlmCalls == 2 && !h.RenderDirLeft &&
                o.Review?.LastVerdict is { Whitespace: 5 } &&
                o.Review.FormatErrors.SequenceEqual([new(2, 1, "format_error: missing_or_invalid_scores")]),
                "later format failure retains the previous verdict and does not retry");
        }
        using (var h = new Harness(Messy()))
        {
            using var cts = new CancellationTokenSource();
            h.Replies.Enqueue("{}");
            h.DuringReview = cts.Cancel;
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, cts.Token);
            Check(o.Kind == OpticalOutcomeKind.Cancelled && h.LlmCalls == 1 && h.Writes == 0 && !h.RenderDirLeft,
                "cancellation before retry removes the render directory");
        }

        // Negative feedback loop: failing verdict, then passing. The model's own "pass":true is ignored.
        using (var h = new Harness(Messy()))
        {
            h.Replies.Enqueue(Fail); h.Replies.Enqueue(Pass);
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Visual == "reviewed" && o.Rounds == 2 && h.Renders == 2 && !h.PngLeft, "hints feed a second round and every PNG is deleted");
            Check(Clean(h.LiveSlide), "hinted result still satisfies hard constraints");
            Check(o.Review?.LastVerdict is { Whitespace: 8 } && o.Review.StopReason == "passed", "outcome carries the last round scores");
        }
        using (var h = new Harness(new Spec(1, 100, 100, 150, 60, 20, 20)))
        {
            h.Replies.Enqueue(Fail.Replace("\"dx\":12", "\"dx\":0.25"));
            h.Replies.Enqueue(Fail.Replace("\"dx\":12", "\"dx\":-0.25"));
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Visual == "reviewed" && h.Rendered.Select(s => s.Boxes.Single().X).SequenceEqual([100, 100.25, 100])
                && h.LiveSlide.Boxes.Single().X == 100, "sub-point hint reaches the shadow and a later reversal is rendered and applied accurately");
        }
        using (var h = new Harness(new Spec(1, 100, 100, 150, 60, 20, 20)))
        {
            h.Replies.Enqueue("""{"whitespace":5,"contrast":8,"flow":6,"balance":8,"hints":[{"id":1,"dx":0.001,"note":"SECRET note"},{"id":42,"dx":5}],"summary":"SECRET slide text"}""");
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Visual == "partial:hints_unsatisfied" && h.Stages.Contains("VisualReview:done") && o.Rounds == 1 && o.Review?.StopReason == "no_effective_hints"
                && o.Review.HintIssues.SequenceEqual([new(1, 42, "unknown_target"), new(1, 1, "below_threshold")]), "partial outcome explains parser and solver rejections");
            Check(o.Review?.LastVerdict is { Whitespace: 5, Contrast: 8, Flow: 6, Balance: 8, Summary: "留白需改善，阅读动线需改善" },
                "review summary never includes free-form model text");
        }
        using (var h = new Harness(Messy()))
        {
            for (int i = 0; i < 5; i++) h.Replies.Enqueue(Fail);
            var o = h.Pipeline().Run(req with { ConsentUpload = true, MaxCriticRounds = 2 }, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.Applied && o.Visual == "partial:hints_unsatisfied" && o.Rounds == 2
                && o.Review?.StopReason == "round_limit" && o.Review.HintIssues.Contains(new(2, 1, "round_limit"))
                && PlanOps.SameSlide(h.Rendered.Last(), h.LiveSlide, 0.01), "round cap keeps the last reviewed geometry and explains unused hints");
        }

        // Degraded paths.
        foreach (var (label, setup, expected) in new (string, Action<Harness>, string)[]
        {
            ("llm not available", h => h.LlmAvailable = false, "skipped:llm_unavailable"),
            ("llm throws", h => h.LlmThrows = new LlmUnavailableException("down"), "skipped:llm_unavailable"),
        })
        {
            using var h = new Harness(Messy()); setup(h);
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.GeometryOnly && o.Visual == expected && h.Writes == 1 && !h.PngLeft && Clean(h.LiveSlide), $"{label}: geometry-only fallback, PNG removed");
        }

        // Read-only original: preview only, even with consent.
        using (var h = new Harness(Messy()))
        {
            var before = h.LiveBytes;
            var o = h.Pipeline().Run(req with { OriginalReadOnly = true, ConsentUpload = true }, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.PreviewOnly && o.Visual == "skipped:read_only_original" && o.Plan != null, "read-only original returns a plan only");
            Check(h.Writes == 0 && h.LlmCalls == 0 && h.Renders == 0 && h.LiveBytes.SequenceEqual(before), "read-only original: no write, no render, no upload");
        }

        // Stale binding, or the user editing during the review.
        using (var h = new Harness(Messy()))
        {
            h.Stale = true;
            var o = h.Pipeline().Run(req, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.Stale && h.Writes == 0, "stale binding aborts before writing");
        }
        using (var h = new Harness(Messy()))
        {
            h.DuringReview = () => ShadowDeck.ApplyPlan(h.Live, 1, new Plan([new Move(3, 300, 200, 300, 60, 0)]));
            var o = h.Pipeline().Run(req with { ConsentUpload = true }, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.Stale && h.Writes == 0, "user edit during the deep pass aborts the write");
        }

        // Cancellation and readback failure.
        using (var h = new Harness(Messy()))
        {
            using var cts = new CancellationTokenSource(); cts.Cancel();
            var o = h.Pipeline().Run(req, cts.Token);
            Check(o.Kind == OpticalOutcomeKind.Cancelled && h.Writes == 0 && !h.ShadowLeft, "cancel before work writes nothing");
        }
        using (var h = new Harness(Messy()))
        {
            h.Tamper = b => b with { Actual = b.Actual.Select(x => x with { X = x.X + 5 }).ToList() };
            var o = h.Pipeline().Run(req, CancellationToken.None);
            Check(o.Kind == OpticalOutcomeKind.Failed && o.Message.Contains("读回"), "readback mismatch is reported as failure");
        }

        // Fast Pass end to end through the same writer.
        using (var h = new Harness(new Spec(1, 41, 29, 301, 52, 28, 20), new Spec(2, 383, 98, 290, 171, 14, 30)))
        {
            var plan = GridSnap.Snap(h.LiveSlide, limits);
            h.MakeWriter().Apply(plan, CancellationToken.None);
            Check(plan.Moves.Count > 0 && GridSnap.Snap(h.LiveSlide, limits).Moves.Count == 0, "fast pass writes once and is stable on a second run");
        }

        // VlmCritic parsing.
        var geo = new Slide2D(720, 405, [new ShapeBox(1, "text", 0, 0, 10, 10, 12, 1)]);
        var v = VlmCritic.Parse("```json\n" + Fail + "\n```", geo);
        Check(!v.Pass && v.Hints.Count == 1 && v.Hints[0].Dx == 12, "fenced reply parsed, model-claimed pass ignored");
        var clamped = VlmCritic.Parse("""{"whitespace":99,"contrast":-4,"flow":8,"balance":8,"hints":[{"id":1,"dx":9999,"fontScale":9},{"id":42,"dx":1}],"summary":"x"}""", geo);
        Check(clamped.Whitespace == 10 && clamped.Contrast == 0 && clamped.Hints.Count == 1 && clamped.Hints[0].Dx <= 120 && clamped.Hints[0].FontScale == 1.0, "scores and hints are clamped, unknown ids dropped");
        var nested = VlmCritic.Parse("""
            {unrelated} {"whitespace":9} } {unfinished
            ```json
            {"scores":{"whitespace":"7","colour_contrast":"9","flow":7,"balance":5},"pass":true,
             "summary":"unbalanced","ignored":"escaped \"quote\", slash \\, and braces } {"}
            ```
            {trailing}
            """, geo);
        Check(nested is { Whitespace: 7, Contrast: 9, Flow: 7, Balance: 5, Pass: false,
            Summary: "视觉重心不均衡", Hints.Count: 0 }, "nested scores, numeric strings, quoted braces and unrelated objects");
        var aliases = VlmCritic.Parse("""[{"message":"other"},{"whitespace":7,"color_contrast":8,"flow":9,"balance":10}]""", geo);
        Check(aliases.Pass && aliases.Contrast == 8 && aliases.Summary == "四项布局评分均达标", "alias and optional fields");
        foreach (var invalid in new[] { "null", "true", "\"NaN\"", "1e900", "\"7,5\"" })
        {
            string bad = "{\"whitespace\":8,\"contrast\":8,\"flow\":8,\"balance\":" + invalid + "}";
            try { VlmCritic.Parse(bad, geo); Check(false, "invalid score"); }
            catch (VlmCritic.CriticFormatException e) { Check(e.Message == "missing_or_invalid_scores", "non-numeric or non-finite score rejected"); }
            Check(VlmCritic.Parse(bad + Pass, geo).Pass, "invalid candidate skipped in favor of complete scores");
        }
        try { VlmCritic.Parse("""{"whitespace":8}""", geo); Check(false, "missing score"); } catch (VlmCritic.CriticFormatException) { Check(true, "missing score rejected"); }

        // HITL exit 1: manual tweak -> proposal -> EMA update with history.
        using (var h = new Harness(Messy()))
        {
            h.Pipeline().Run(req, CancellationToken.None);
            var suggested = h.LiveSlide;
            var tracker = new ManualTweakTracker(stableSamples: 3);
            tracker.Begin("b1", suggested);
            Check(tracker.Observe("b1", suggested) == null, "no change, no proposal");
            var tweaked = PlanOps.Apply(suggested, new Plan([new Move(1, suggested.Boxes[0].X + 24, suggested.Boxes[0].Y, suggested.Boxes[0].W, suggested.Boxes[0].H, 0)]));
            Check(tracker.Observe("b1", tweaked) == null && tracker.Observe("b1", tweaked) == null, "a tweak must stay stable before it counts");
            var proposal = tracker.Observe("b1", tweaked);
            Check(proposal is { Moved: 1 } && tracker.Observe("b1", tweaked) == null, "one proposal per stable tweak");

            var deckFeatures = StyleExtractor.Extract(h.Live);
            var profile = StyleModeler.Build([deckFeatures]);
            var updated = tracker.Confirm(proposal!.Id, profile);
            Check(updated["version"]!.GetValue<int>() == profile["version"]!.GetValue<int>() + 1 && profile["version"]!.GetValue<int>() == 1, "confirm yields a new profile version and leaves the old one intact");
            var library = new StyleLibrary(Path.Combine(h.Dir, "styles"));
            var first = library.Save(profile); library.Activate(first["id"]!.ToString());
            var second = library.Save(updated);
            var row = library.List().Single();
            Check(row["versions"]!.AsArray().Select(x => x!.GetValue<int>()).SequenceEqual([1, 2]) && second["id"]!.ToString() == first["id"]!.ToString(), "confirmed tweak is saved as version 2 of the same profile");
            Check(library.Rollback(first["id"]!.ToString(), 1)["version"]!.GetValue<int>() == 1 && library.List().Single()["versions"]!.AsArray().Count == 2, "rollback keeps the newer version in history");
            try { tracker.Confirm(proposal.Id, profile); Check(false, "double confirm"); } catch (InvalidOperationException) { Check(true, "a proposal confirms only once"); }

            tracker.Begin("b1", suggested);
            for (int i = 0; i < 3; i++) tracker.Observe("b1", tweaked);
            var again = tracker.Pending!; tracker.Dismiss(again.Id);
            Check(tracker.Observe("b1", tweaked) == null && tracker.Pending == null, "dismissed tweak is not proposed again");

            tracker.Begin("b1", suggested);
            Check(tracker.Observe("b2", tweaked) == null && !tracker.Active, "other binding ends tracking");
            tracker.Begin("b1", suggested);
            Check(tracker.Observe("b1", new Slide2D(720, 405, suggested.Boxes.Take(2).ToList())) == null && !tracker.Active, "structural edits end tracking silently");
        }
        return n;
    }

    static byte[] ReadEntry(string pptx, string name)
    {
        using var z = ZipFile.OpenRead(pptx); using var s = z.GetEntry(name)!.Open(); using var m = new MemoryStream(); s.CopyTo(m); return m.ToArray();
    }
}
