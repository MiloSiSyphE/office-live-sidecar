// Pure-OOXML slide geometry read/write on a COPY of a .pptx. COM-free by contract (see Optical/Contract.cs).
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

internal static class ShadowDeck
{
    const double EmuPerPt = 12700;
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    static readonly XNamespace Pkg = "http://schemas.openxmlformats.org/package/2006/relationships";

    sealed record Rel(string Id, string Type, string Target);
    sealed record Shape(ShapeBox Box, XElement El);
    sealed record Parsed(string SlidePath, XDocument Slide, double Width, double Height, IReadOnlyList<Shape> Shapes, int Unresolved);

    public static Slide2D ReadSlide(string pptx, int slideIndex) => ReadSlide(pptx, slideIndex, out _);

    /// <summary>unresolved counts top-level shapes skipped because neither they nor their layout/master placeholder carry geometry.</summary>
    public static Slide2D ReadSlide(string pptx, int slideIndex, out int unresolved)
    {
        using var zip = OpenZip(pptx);
        var deck = Parse(zip, slideIndex);
        unresolved = deck.Unresolved;
        return new Slide2D(deck.Width, deck.Height, deck.Shapes.Select(s => s.Box).ToList());
    }

    public static void ApplyPlan(string pptx, int slideIndex, Plan plan)
    {
        string tmp = $"{pptx}.{Guid.NewGuid():N}.tmp";
        try
        {
            using (var zip = OpenZip(pptx))
            {
                var deck = Parse(zip, slideIndex);
                // ToList validates every move before the first edit; the file is only touched by the final Move.
                var edits = plan.Moves.Select(m => (Move: m, Shape: Editable(deck, m, slideIndex))).ToList();
                if (edits.Count == 0) return;
                foreach (var (move, shape) in edits)
                {
                    SetGeometry(shape.El, move);
                    if (move.FontPt > 0) SetFont(shape.El, move.FontPt);
                }
                using var outFile = new FileStream(tmp, FileMode.CreateNew);
                using var outZip = new ZipArchive(outFile, ZipArchiveMode.Create);
                foreach (var entry in zip.Entries)
                {
                    var copy = outZip.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                    copy.LastWriteTime = entry.LastWriteTime;
                    using var to = copy.Open();
                    if (entry.FullName == deck.SlidePath) Save(deck.Slide, to);
                    else { using var from = entry.Open(); from.CopyTo(to); }
                }
            }
            File.Move(tmp, pptx, overwrite: true);
        }
        finally { File.Delete(tmp); }
    }

    static Shape Editable(Parsed deck, Move m, int slideIndex)
    {
        if (!double.IsFinite(m.X + m.Y + m.W + m.H + m.FontPt) || m.W < 0 || m.H < 0 || m.FontPt < 0)
            throw new ArgumentException($"move for shape {m.Id} has invalid numbers", "plan");
        return deck.Shapes.FirstOrDefault(s => s.Box.Id == m.Id) is { Box.Locked: false } shape
            ? shape
            : throw new ArgumentException($"shape {m.Id} is unknown or locked on slide {slideIndex}", "plan");
    }

    static Parsed Parse(ZipArchive zip, int slideIndex)
    {
        const string presPath = "ppt/presentation.xml";
        var pres = Load(zip, presPath).Root!;
        // Slide order lives in sldIdLst, never in file names.
        var ids = pres.Descendants(P + "sldId").Select(s => (string?)s.Attribute(R + "id")).ToList();
        if (slideIndex < 1 || slideIndex > ids.Count)
            throw new ArgumentOutOfRangeException(nameof(slideIndex), slideIndex, $"deck has {ids.Count} slides");
        var slidePath = Rels(zip, presPath).FirstOrDefault(r => r.Id == ids[slideIndex - 1])?.Target
            ?? throw new FormatException("slide relationship missing from presentation.xml.rels");
        var size = pres.Element(P + "sldSz") ?? throw new FormatException("presentation.xml has no sldSz");
        var slide = Load(zip, slidePath);
        var tree = slide.Root!.Element(P + "cSld")?.Element(P + "spTree") ?? throw new FormatException("slide has no spTree");
        var ancestors = new Lazy<List<XDocument>>(() => Ancestors(zip, slidePath));

        var shapes = new List<Shape>();
        int unresolved = 0;
        foreach (var el in tree.Elements().Where(e => e.Name.Namespace == P && e.Name.LocalName is "sp" or "pic" or "graphicFrame" or "grpSp"))
        {
            var nv = el.Elements().FirstOrDefault(e => e.Name.LocalName.StartsWith("nv"));
            var ph = nv?.Element(P + "nvPr")?.Element(P + "ph");
            var xfrm = Xfrm(el) ?? (ph == null ? null : Inherited(ph, ancestors.Value));
            if ((int?)nv?.Element(P + "cNvPr")?.Attribute("id") is not int id || xfrm == null) { unresolved++; continue; }
            var off = xfrm.Element(A + "off");
            var ext = xfrm.Element(A + "ext");
            var body = el.Element(P + "txBody");
            int chars = body?.Descendants(A + "t").Sum(t => PlanOps.CountText(t.Value)) ?? 0;
            int lines = body == null ? 1 : Math.Max(1, body.Elements(A + "p").Count() + body.Descendants(A + "br").Count());
            bool locked = el.Name.LocalName == "grpSp" || ((long?)xfrm.Attribute("rot") ?? 0) != 0;
            shapes.Add(new Shape(new ShapeBox(id, Kind(el, ph), Pt(off, "x"), Pt(off, "y"), Pt(ext, "cx"), Pt(ext, "cy"), FontPt(el, chars), chars, locked) { TextLineCount = lines }, el));
        }
        return new Parsed(slidePath, slide, Pt(size, "cx"), Pt(size, "cy"), shapes, unresolved);
    }

    static double Pt(XElement? e, string attr) => ((double?)e?.Attribute(attr) ?? 0) / EmuPerPt;

    static XElement? Xfrm(XElement shape) => shape.Name.LocalName switch
    {
        "graphicFrame" => shape.Element(P + "xfrm"),
        "grpSp" => shape.Element(P + "grpSpPr")?.Element(A + "xfrm"),
        _ => shape.Element(P + "spPr")?.Element(A + "xfrm"),
    };

    static string Kind(XElement shape, XElement? ph) => (string?)ph?.Attribute("type") switch
    {
        "title" or "ctrTitle" => "title",
        "body" or "subTitle" => "body",
        "pic" => "picture",
        _ => shape.Name.LocalName switch
        {
            "pic" => "picture",
            "graphicFrame" => shape.Descendants(C + "chart").Any() ? "chart" : shape.Descendants(A + "tbl").Any() ? "table" : "shape",
            "sp" when shape.Element(P + "txBody") != null => "text",
            _ => "shape",
        },
    };

    static double FontPt(XElement shape, int chars)
    {
        if (chars == 0) return 0;
        var body = shape.Element(P + "txBody");
        var text = body?.Descendants(A + "t").FirstOrDefault(t => PlanOps.CountText(t.Value) > 0);
        var paragraph = text?.Ancestors(A + "p").FirstOrDefault()?.Element(A + "pPr");
        var level = (int?)paragraph?.Attribute("lvl") ?? 0;
        var style = body?.Element(A + "lstStyle")?.Element(A + $"lvl{level + 1}pPr");
        return ((int?)text?.Parent?.Element(A + "rPr")?.Attribute("sz") ??
            (int?)paragraph?.Element(A + "defRPr")?.Attribute("sz") ??
            (int?)style?.Element(A + "defRPr")?.Attribute("sz") ?? 1800) / 100.0;
    }

    // Layout first, then master: a layout title usually has no xfrm of its own and defers to the master.
    static XElement? Inherited(XElement ph, IEnumerable<XDocument> ancestors) =>
        ancestors.Select(doc => Placeholder(doc, ph)).FirstOrDefault(x => x != null);

    static XElement? Placeholder(XDocument doc, XElement ph)
    {
        static XElement? PhOf(XElement sp) => sp.Element(P + "nvSpPr")?.Element(P + "nvPr")?.Element(P + "ph");
        var candidates = (doc.Root?.Element(P + "cSld")?.Element(P + "spTree")?.Elements(P + "sp") ?? [])
            .Where(s => PhOf(s) != null && Xfrm(s) != null)
            .ToList();
        var idx = (string?)ph.Attribute("idx");
        // idx pairs a slide placeholder with its layout twin; type is the fallback because master idx values differ.
        var match = candidates.FirstOrDefault(s => idx != null && (string?)PhOf(s)!.Attribute("idx") == idx)
            ?? candidates.FirstOrDefault(s => PhType(PhOf(s)!) == PhType(ph));
        return match == null ? null : Xfrm(match);
    }

    static string PhType(XElement ph) => (string?)ph.Attribute("type") switch
    {
        "ctrTitle" => "title",
        null or "obj" or "subTitle" => "body",
        var t => t,
    };

    static List<XDocument> Ancestors(ZipArchive zip, string slidePath)
    {
        var chain = new List<XDocument>();
        var part = slidePath;
        foreach (var type in new[] { "/slideLayout", "/slideMaster" })
        {
            var next = Rels(zip, part).FirstOrDefault(r => r.Type.EndsWith(type))?.Target;
            if (next == null || zip.GetEntry(next) == null) break;
            chain.Add(Load(zip, next));
            part = next;
        }
        return chain;
    }

    static void SetGeometry(XElement shape, Move m)
    {
        var xfrm = Xfrm(shape) ?? NewXfrm(shape);
        var off = xfrm.Element(A + "off");
        if (off == null) xfrm.AddFirst(off = new XElement(A + "off"));
        var ext = xfrm.Element(A + "ext");
        if (ext == null) off.AddAfterSelf(ext = new XElement(A + "ext"));
        off.SetAttributeValue("x", Emu(m.X));
        off.SetAttributeValue("y", Emu(m.Y));
        ext.SetAttributeValue("cx", Emu(m.W));
        ext.SetAttributeValue("cy", Emu(m.H));
    }

    static XElement NewXfrm(XElement shape)
    {
        if (shape.Name.LocalName == "graphicFrame")
        {
            var frame = new XElement(P + "xfrm");
            shape.Elements().First(e => e.Name.LocalName.StartsWith("nv")).AddAfterSelf(frame);
            return frame;
        }
        var xfrm = new XElement(A + "xfrm");
        (shape.Element(P + "spPr") ?? throw new FormatException("shape has no spPr")).AddFirst(xfrm);
        return xfrm;
    }

    static long Emu(double pt) => (long)Math.Round(pt * EmuPerPt);

    static void SetFont(XElement shape, double pt)
    {
        foreach (var run in shape.Descendants(A + "r").Where(r => r.Element(A + "rPr") == null).ToList())
            run.AddFirst(new XElement(A + "rPr"));
        foreach (var props in shape.Descendants(A + "rPr"))
            props.SetAttributeValue("sz", (int)Math.Round(pt * 100));
    }

    static ZipArchive OpenZip(string pptx)
    {
        try { return ZipFile.OpenRead(pptx); }
        catch (InvalidDataException e) { throw new FormatException("not a valid .pptx (zip) file", e); }
    }

    static XDocument Load(ZipArchive zip, string path)
    {
        var entry = zip.GetEntry(path) ?? throw new FormatException($"missing part {path}");
        try
        {
            using var s = entry.Open();
            // PreserveWhitespace keeps whitespace-only a:t runs intact.
            return XDocument.Load(s, LoadOptions.PreserveWhitespace);
        }
        catch (Exception e) when (e is XmlException or InvalidDataException)
        {
            throw new FormatException($"unreadable part {path}", e);
        }
    }

    static void Save(XDocument doc, Stream to)
    {
        using var writer = XmlWriter.Create(to, new XmlWriterSettings { Encoding = new UTF8Encoding(false) });
        doc.Save(writer);
    }

    static List<Rel> Rels(ZipArchive zip, string part)
    {
        var dir = part[..part.LastIndexOf('/')];
        var relsPath = $"{dir}/_rels/{Path.GetFileName(part)}.rels";
        if (zip.GetEntry(relsPath) == null) return [];
        return Load(zip, relsPath).Descendants(Pkg + "Relationship")
            .Where(r => (string?)r.Attribute("TargetMode") != "External")
            .Select(r => new Rel((string?)r.Attribute("Id") ?? "", (string?)r.Attribute("Type") ?? "", Resolve(dir, (string?)r.Attribute("Target") ?? "")))
            .ToList();
    }

    // Relationship targets are relative to the source part's folder unless they start with '/'.
    static string Resolve(string dir, string target)
    {
        target = Uri.UnescapeDataString(target);
        var segments = new List<string>();
        foreach (var s in (target.StartsWith('/') ? target : $"{dir}/{target}").Split('/'))
        {
            if (s == "..") { if (segments.Count > 0) segments.RemoveAt(segments.Count - 1); }
            else if (s is not ("." or "")) segments.Add(s);
        }
        return string.Join('/', segments);
    }
}
