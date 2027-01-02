// The ONLY COM-touching code of the v2.1 optical features. Everything in Optical/ is COM-free and reaches
// PowerPoint solely through these three thin boundaries:
//   1. SaveCopyAs   -> shadow copy            (IShadowCloner)
//   2. Slide.Export -> off-screen PNG         (ISlideRenderer)
//   3. one-shot batch write + readback        (ISlideWriter)
// All members must run on the host STA. Background work marshals in via Program.OnSta.
using System.Runtime.InteropServices;

internal static class OpticalHost
{
    const int SaveAsOpenXml = 24;

    public static int SlideIndexOf(int slideId) => (int)((dynamic)Office.BoundDocument()).Slides.FindBySlideID(slideId).SlideIndex;

    /// <summary>Reads the pinned slide as plain geometry. Groups and rotated shapes are Locked (never moved).</summary>
    public static Slide2D ReadLive(int slideId)
    {
        dynamic doc = Office.Doc();
        dynamic slide = doc.Slides.FindBySlideID(slideId);
        var boxes = new List<ShapeBox>();
        for (int i = 1; i <= (int)slide.Shapes.Count; i++)
        {
            dynamic sh = slide.Shapes[i];
            int type = (int)sh.Type;
            string kind = "shape";
            double width = (double)sh.Width, height = (double)sh.Height;
            double font = 0, textHeight = 0; int chars = 0, lines = 1; bool mixedFonts = false;
            try
            {
                if (type == 14)
                {
                    int ph = (int)sh.PlaceholderFormat.Type;
                    kind = ph is 1 or 3 ? "title" : ph is 2 or 4 or 7 ? "body" : "text";
                }
                else if (type == 3 || sh.HasChart != 0) kind = "chart";
                else if (sh.HasTable != 0) kind = "table";
                else if (type is 11 or 13) kind = "picture";
                else if (type == 17) kind = "text";
                if (sh.HasTextFrame != 0 && sh.TextFrame.HasText != 0)
                {
                    dynamic range = sh.TextFrame.TextRange;
                    string text = (string)range.Text;
                    chars = PlanOps.CountText(text);
                    if (chars > 0)
                    {
                        lines = text.Replace("\r\n", "\n", StringComparison.Ordinal).Count(PlanOps.IsTextBreak) + 1;
                        // If Office cannot measure the laid-out text, retain the existing height.
                        textHeight = height;
                        font = (double)range.Font.Size;
                        mixedFonts = !double.IsFinite(font) || font <= 0;
                        if (mixedFonts)
                        {
                            int first = 0;
                            while (PlanOps.IsTextBreak(text[first])) first++;
                            font = (double)range.Characters(first + 1, 1).Font.Size;
                        }
                        dynamic frame = sh.TextFrame2;
                        double bound = (double)frame.TextRange.BoundHeight;
                        double need = bound + (double)frame.MarginTop + (double)frame.MarginBottom;
                        if (bound > 0 && double.IsFinite(need) && need > 0) textHeight = need;
                    }
                }
            }
            catch (COMException) { }
            bool locked = type == 6 || Math.Abs((double)sh.Rotation) > 0.01;
            boxes.Add(new ShapeBox((int)sh.Id, kind, (double)sh.Left, (double)sh.Top, width, height, font, chars, locked, mixedFonts)
            {
                TextLineCount = lines, TextMinHeight = textHeight, TextMinWidth = chars > 0 ? width : 0,
            });
        }
        return new Slide2D((double)doc.PageSetup.SlideWidth, (double)doc.PageSetup.SlideHeight, boxes);
    }

    internal sealed record ShapeContent(int Id, string Name, string Text, double Rotation);

    internal static ShapeContent[] Content(int slideId, bool includeText = true)
    {
        dynamic slide = ((dynamic)Office.BoundDocument()).Slides.FindBySlideID(slideId);
        var content = new List<ShapeContent>();
        for (int i = 1; i <= (int)slide.Shapes.Count; i++)
        {
            dynamic shape = slide.Shapes[i];
            string text = includeText && shape.HasTextFrame != 0 && shape.TextFrame.HasText != 0
                ? (string)shape.TextFrame.TextRange.Text : "";
            content.Add(new ShapeContent((int)shape.Id, (string)shape.Name, text, (double)shape.Rotation));
        }
        return content.OrderBy(x => x.Id).ToArray();
    }

    public sealed class Cloner : IShadowCloner
    {
        public string Clone(CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            string path = Path.Combine(Path.GetTempPath(), "pptlive-shadow-" + Guid.NewGuid().ToString("N") + ".pptx");
            try { ((dynamic)Office.BoundDocument()).SaveCopyAs(path, SaveAsOpenXml); }
            catch { File.Delete(path); throw; }
            return path;
        }
    }

    /// <summary>Opens the shadow windowless and read-only, exports one slide, closes it. Never touches the pinned window.</summary>
    public sealed class Renderer : ISlideRenderer
    {
        public void RenderPng(string deckPath, int slideIndex, string pngPath, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            dynamic shadow = Office.App().Presentations.Open(deckPath, -1, 0, 0);
            try
            {
                double ratio = (double)shadow.PageSetup.SlideHeight / (double)shadow.PageSetup.SlideWidth;
                shadow.Slides[slideIndex].Export(pngPath, "PNG", 1280, (int)Math.Round(1280 * ratio));
            }
            finally { try { shadow.Close(); } catch (COMException) { } }
        }
    }

    /// <summary>
    /// One-shot batch write. All targets are resolved and checked BEFORE the first write; if a COM write
    /// still fails midway, the pre-image of the shapes already touched is restored best-effort.
    /// </summary>
    public sealed class Writer(int slideId) : ISlideWriter
    {
        public WriteBack Apply(Plan plan, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            Office.RequireWritable();
            dynamic slide = ((dynamic)Office.Doc()).Slides.FindBySlideID(slideId);
            var byId = new Dictionary<int, object>();
            for (int i = 1; i <= (int)slide.Shapes.Count; i++) { dynamic sh = slide.Shapes[i]; byId[(int)sh.Id] = sh; }
            var targets = new List<(Move move, dynamic shape, double[] before, double font)>();
            foreach (var m in plan.Moves)
            {
                if (!byId.TryGetValue(m.Id, out var o)) throw new IOException($"目标对象 #{m.Id} 已不存在，未写入。");
                dynamic sh = o;
                if ((int)sh.Type == 6 || Math.Abs((double)sh.Rotation) > 0.01)
                    throw new IOException($"对象 #{m.Id} 为固定对象，未写入。");
                double font = 0;
                if (m.FontPt > 0)
                {
                    if (sh.HasTextFrame == 0 || sh.TextFrame.HasText == 0)
                        throw new IOException($"对象 #{m.Id} 已无文本，未写入。");
                    font = (double)sh.TextFrame.TextRange.Font.Size;
                    if (!double.IsFinite(font) || font <= 0 || m.FontPt > font + 0.005)
                        throw new IOException($"对象 #{m.Id} 的字号已变化或使用混合字号，未写入。");
                }
                targets.Add((m, sh, new[] { (double)sh.Left, (double)sh.Top, (double)sh.Width, (double)sh.Height }, font));
            }
            int done = 0;
            try
            {
                foreach (var t in targets)
                {
                    ct.ThrowIfCancellationRequested();
                    dynamic sh = t.shape;
                    if (Math.Abs(t.move.W - t.before[2]) > 0.005) sh.Width = (float)t.move.W;
                    if (Math.Abs(t.move.H - t.before[3]) > 0.005) sh.Height = (float)t.move.H;
                    if (Math.Abs(t.move.X - (double)sh.Left) > 0.005) sh.Left = (float)t.move.X;
                    if (Math.Abs(t.move.Y - (double)sh.Top) > 0.005) sh.Top = (float)t.move.Y;
                    if (t.move.FontPt > 0 && sh.HasTextFrame != 0 && sh.TextFrame.HasText != 0) sh.TextFrame.TextRange.Font.Size = (float)t.move.FontPt;
                    done++;
                }
            }
            catch (Exception e) when (e is COMException or OperationCanceledException)
            {
                foreach (var t in targets.Take(done + 1))
                    try
                    {
                        dynamic sh = t.shape;
                        sh.Left = (float)t.before[0]; sh.Top = (float)t.before[1]; sh.Width = (float)t.before[2]; sh.Height = (float)t.before[3];
                        if (t.move.FontPt > 0 && t.font > 0 && sh.HasTextFrame != 0 && sh.TextFrame.HasText != 0) sh.TextFrame.TextRange.Font.Size = (float)t.font;
                    }
                    catch (COMException) { }
                if (e is OperationCanceledException) throw;
                throw new IOException("写回失败，已尽力还原本批改动：" + e.Message, e);
            }
            var actual = ReadLive(slideId);
            return new WriteBack(true, actual.Boxes, $"{targets.Count} shapes");
        }
    }
}
