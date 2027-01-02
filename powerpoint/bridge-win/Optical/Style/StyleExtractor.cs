// Reads layout facts straight from the .pptx package (ZIP + OOXML). Text is only counted, never kept.
using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

/// <summary>One shape reduced to kind and a bbox on the 24x16 grid. No text, names or alt text.</summary>
internal sealed record SkelItem(string Kind, int X, int Y, int W, int H);

internal sealed record SlideFeatures(int Index, IReadOnlyDictionary<string, double> Samples, IReadOnlyList<SkelItem> Skeleton,
    IReadOnlyDictionary<string, int> Colors, IReadOnlyDictionary<string, int> TitleFonts, IReadOnlyDictionary<string, int> BodyFonts,
    IReadOnlyList<double> CornerRadii);

/// <summary>Everything the modeler needs from one deck. Skipped holds one content-free reason per unreadable slide.</summary>
internal sealed record DeckFeatures(string Hash8, double SlideW, double SlideH, IReadOnlyList<SlideFeatures> Slides, IReadOnlyList<string> Skipped);

internal static class StyleExtractor
{
    public const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main",
        P = "http://schemas.openxmlformats.org/presentationml/2006/main",
        R = RelNs,
        PackageRels = "http://schemas.openxmlformats.org/package/2006/relationships";
    static readonly Regex Hex6 = new("^[0-9A-Fa-f]{6}$");
    const double EmuPerPt = 12700, DefaultW = 960, DefaultH = 540, DefaultFontPt = 18;
    const long MaxPartBytes = 32L << 20;

    /// <summary>Throws FormatException when the file is not a .pptx. A bad slide is skipped, never fatal.</summary>
    public static DeckFeatures Extract(string pptxPath)
    {
        using var file = File.OpenRead(pptxPath);
        string hash8 = Convert.ToHexString(SHA256.HashData(file))[..8].ToLowerInvariant();
        file.Position = 0;
        ZipArchive zip;
        try { zip = new ZipArchive(file, ZipArchiveMode.Read); }
        catch (InvalidDataException) { throw new FormatException("not a .pptx (zip) file"); }
        using (zip)
        {
            var pkg = new Pkg(zip);
            var defaultTheme = new Lazy<XDocument?>(pkg.DefaultTheme);
            XDocument pres;
            try { pres = pkg.Xml("ppt/presentation.xml") ?? throw new FormatException("missing ppt/presentation.xml"); }
            catch (Exception e) when (e is XmlException or InvalidDataException) { throw new FormatException("unreadable ppt/presentation.xml"); }
            var size = pres.Descendants(P + "sldSz").FirstOrDefault();
            double w = Dimension(size?.Attribute("cx"), DefaultW), h = Dimension(size?.Attribute("cy"), DefaultH);

            // Presentation order is sldIdLst + relationships; slide file names say nothing about order.
            var rels = pkg.Rels("ppt/presentation.xml");
            var slides = new List<SlideFeatures>();
            var skipped = new List<string>();
            int index = 0;
            foreach (var slideId in pres.Descendants(P + "sldId"))
            {
                index++;
                try
                {
                    if (!rels.TryGetValue((string?)slideId.Attribute(R + "id") ?? "", out var rel)) { skipped.Add($"slide {index}: unresolved relationship"); continue; }
                    var doc = pkg.Xml(rel.Target);
                    if (doc == null) { skipped.Add($"slide {index}: part missing"); continue; }
                    slides.Add(ReadSlide(pkg, index, rel.Target, doc, defaultTheme, w, h));
                }
                catch (Exception e) { skipped.Add($"slide {index}: {e.GetType().Name}"); }
            }
            return new DeckFeatures(hash8, w, h, slides, skipped);
        }
    }

    static SlideFeatures ReadSlide(Pkg pkg, int index, string part, XDocument doc, Lazy<XDocument?> defaultTheme, double w, double h)
    {
        var tree = doc.Descendants(P + "spTree").FirstOrDefault() ?? throw new FormatException("no shape tree");
        var layout = pkg.Related(part, "/slideLayout");
        var master = layout == null ? null : pkg.Related(layout.Value.Part, "/slideMaster");
        var ctx = new Inherit(layout?.Doc, master?.Doc, master?.Doc.Descendants(P + "txStyles").FirstOrDefault());
        var theme = (master is { } m ? pkg.Related(m.Part, "/theme")?.Doc : null) ?? defaultTheme.Value;
        var boxes = new List<ShapeBox>();
        var spacings = new List<double>();
        int position = 0;
        foreach (var el in tree.Elements())
            if (ReadBox(el, ++position, ctx, spacings) is { } box) boxes.Add(box);

        var slide = new Slide2D(w, h, boxes);
        var skeleton = StyleMetrics.Content(slide).Select(b => Cell(b, slide)).ToList();
        var colors = doc.Descendants(A + "srgbClr").Select(c => (string?)c.Attribute("val")).OfType<string>()
            .Where(v => Hex6.IsMatch(v)).GroupBy(v => "#" + v.ToUpperInvariant()).ToDictionary(g => g.Key, g => g.Count());
        var (titles, bodies) = ReadFonts(tree, ctx, theme?.Descendants(A + "fontScheme").FirstOrDefault());
        var radii = tree.Descendants(P + "spPr").Elements(A + "prstGeom")
            .Where(g => (string?)g.Attribute("prst") == "roundRect").Select(CornerRadius).ToList();
        return new SlideFeatures(index, StyleMetrics.Measure(slide, spacings.Count > 0 ? spacings.Average() : 0), skeleton, colors, titles, bodies, radii);
    }

    static (Dictionary<string, int> Titles, Dictionary<string, int> Bodies) ReadFonts(XElement tree, Inherit ctx, XElement? theme)
    {
        var titles = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var bodies = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        string? ThemeFont(bool major, string script) =>
            Typeface(theme?.Element(A + (major ? "majorFont" : "minorFont")), script);
        string? Resolve(string? family, bool major, string script) => family switch
        {
            "+mj-lt" => ThemeFont(true, "latin"),
            "+mj-ea" => ThemeFont(true, "ea"),
            "+mn-lt" => ThemeFont(false, "latin"),
            "+mn-ea" => ThemeFont(false, "ea"),
            null => ThemeFont(major, script),
            _ => family,
        };
        string[] scripts = ["latin", "ea"];
        void Count(Dictionary<string, int> counts, IEnumerable<string?> families)
        {
            foreach (var family in families.OfType<string>().Distinct(StringComparer.OrdinalIgnoreCase))
                counts[family] = counts.GetValueOrDefault(family) + 1;
        }
        foreach (var shape in tree.Descendants(P + "sp"))
        {
            var ph = PhOf(shape);
            string? role = ph == null ? null : Role(ph);
            if (role is "dt" or "ftr" or "sldNum" or "hdr") continue;
            bool title = role == "title";
            string? fontRef = (string?)shape.Element(P + "style")?.Element(A + "fontRef")?.Attribute("idx");
            bool major = fontRef is "major" || fontRef != "minor" && title;
            var inherited = new[] { shape, ph == null ? null : Holder(ctx.Layout, ph), ph == null ? null : Holder(ctx.Master, ph) };
            var masterStyle = ctx.TextStyles?.Element(P + (title ? "titleStyle" : ph != null ? "bodyStyle" : "otherStyle"));
            foreach (var para in shape.Element(P + "txBody")?.Elements(A + "p") ?? [])
            {
                var paraProps = para.Element(A + "pPr");
                int level = Math.Clamp((int)(Num(paraProps?.Attribute("lvl")) ?? 0), 0, 8) + 1;
                var levelName = A + $"lvl{level}pPr";
                var defaults = inherited.Select(s => s?.Element(P + "txBody")?.Element(A + "lstStyle")?.Element(levelName))
                    .Append(masterStyle?.Element(levelName)).Prepend(paraProps).Select(p => p?.Element(A + "defRPr")).ToArray();
                foreach (var run in para.Elements().Where(r => r.Name == A + "r" || r.Name == A + "fld"))
                {
                    if (string.IsNullOrWhiteSpace((string?)run.Element(A + "t"))) continue;
                    Count(title ? titles : bodies, scripts.Select(script => Resolve(
                        Typeface(run.Element(A + "rPr"), script) ?? defaults.Select(p => Typeface(p, script)).OfType<string>().FirstOrDefault(), major, script)));
                }
            }
        }
        if (titles.Count == 0) Count(titles, scripts.Select(s => ThemeFont(true, s)));
        if (bodies.Count == 0) Count(bodies, scripts.Select(s => ThemeFont(false, s)));
        return (titles, bodies);
    }

    static string? Typeface(XElement? props, string script)
    {
        var value = ((string?)props?.Element(A + script)?.Attribute("typeface"))?.Trim();
        return value is "+mj-lt" or "+mj-ea" or "+mn-lt" or "+mn-ea" ? value : StyleModeler.FontName(value);
    }

    // DrawingML roundRect uses a 1/100000 factor of the shorter edge (default 16667).
    static double CornerRadius(XElement geometry)
    {
        string? formula = (string?)geometry.Element(A + "avLst")?.Elements(A + "gd")
            .FirstOrDefault(g => (string?)g.Attribute("name") == "adj")?.Attribute("fmla");
        return formula is not null && formula.StartsWith("val ", StringComparison.Ordinal)
            && int.TryParse(formula.AsSpan(4), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value)
            ? Math.Clamp(value, 0, 50000) / 100000.0 : 0.16667;
    }

    /// <summary>Layout and master documents a placeholder inherits geometry and text defaults from.</summary>
    sealed record Inherit(XDocument? Layout, XDocument? Master, XElement? TextStyles);

    static ShapeBox? ReadBox(XElement el, int position, Inherit ctx, List<double> spacings)
    {
        string tag = el.Name.LocalName;
        if (el.Name.Namespace != P || tag is not ("sp" or "pic" or "graphicFrame" or "grpSp")) return null;
        var props = el.Elements().FirstOrDefault();
        var ph = props?.Descendants(P + "ph").FirstOrDefault();
        string? phType = (string?)ph?.Attribute("type");
        if (phType is "dt" or "ftr" or "sldNum" or "hdr") return null;   // furniture sits in the margins by design
        var frame = Frame(el) ?? (ph == null ? null : Frame(Holder(ctx.Layout, ph)) ?? Frame(Holder(ctx.Master, ph)));
        if (frame is not { } f) return null;
        int id = (int)(Num(props?.Descendants(P + "cNvPr").FirstOrDefault()?.Attribute("id")) ?? position);

        string kind;
        double font = 0;
        int chars = 0;
        switch (tag)
        {
            case "pic": kind = "picture"; break;
            case "grpSp": kind = "shape"; break;   // a group is one shape; its text is not sampled
            case "graphicFrame":
                string uri = (string?)el.Descendants(A + "graphicData").FirstOrDefault()?.Attribute("uri") ?? "";
                kind = uri.EndsWith("/chart") ? "chart" : uri.EndsWith("/table") ? "table" : "shape";
                break;
            default:
                bool title = phType is "title" or "ctrTitle";
                var (size, count, lines) = ReadText(el, ph, ctx, title);
                if (ph != null && count == 0) return null;   // an empty placeholder draws nothing
                kind = title ? "title" : ph != null ? "body" : count > 0 ? "text" : "shape";
                (font, chars) = (size, count);
                if (!title) spacings.AddRange(lines);
                break;
        }
        return new ShapeBox(id, kind, f.X, f.Y, f.W, f.H, font, chars);
    }

    /// <summary>Dominant font size by character count, character count, and per-paragraph line spacing ratios.</summary>
    static (double Size, int Chars, List<double> Spacings) ReadText(XElement sp, XElement? ph, Inherit ctx, bool title)
    {
        XElement?[] chain = [sp, ph == null ? null : Holder(ctx.Layout, ph), ph == null ? null : Holder(ctx.Master, ph)];
        var style = ctx.TextStyles?.Element(P + (title ? "titleStyle" : ph != null ? "bodyStyle" : "otherStyle"));
        double? inheritedSize = Lvl1(chain, style, l => Num(l.Element(A + "defRPr")?.Attribute("sz")) / 100);
        double? inheritedLine = Lvl1(chain, style, l => Percent(l.Element(A + "lnSpc")));
        var bySize = new Dictionary<double, int>();
        var spacings = new List<double>();
        foreach (var para in sp.Descendants(A + "p"))
        {
            int paraChars = 0;
            foreach (var run in para.Elements(A + "r"))
            {
                int c = (run.Element(A + "t")?.Value ?? "").Count(ch => !char.IsWhiteSpace(ch));
                if (c == 0) continue;
                double size = Num(run.Element(A + "rPr")?.Attribute("sz")) / 100 ?? inheritedSize ?? DefaultFontPt;
                bySize[size] = bySize.GetValueOrDefault(size) + c;
                paraChars += c;
            }
            if (paraChars > 0 && (Percent(para.Element(A + "pPr")?.Element(A + "lnSpc")) ?? inheritedLine) is double ratio) spacings.Add(ratio);
        }
        double dominant = bySize.Count == 0 ? 0 : bySize.OrderByDescending(kv => kv.Value).ThenBy(kv => kv.Key).First().Key;
        return (dominant, bySize.Values.Sum(), spacings);
    }

    /// <summary>First first-level value found on the slide shape, its layout placeholder, its master placeholder, then the master text style.</summary>
    static double? Lvl1(XElement?[] chain, XElement? style, Func<XElement, double?> pick)
    {
        var levels = chain.Select(s => s?.Element(P + "txBody")?.Element(A + "lstStyle")?.Element(A + "lvl1pPr")).Append(style?.Element(A + "lvl1pPr"));
        foreach (var level in levels)
            if (level != null && pick(level) is double v) return v;
        return null;
    }

    static double? Percent(XElement? lnSpc) => Num(lnSpc?.Element(A + "spcPct")?.Attribute("val")) / 100000;

    /// <summary>The layout or master placeholder a slide placeholder inherits from: same idx, else same role.</summary>
    static XElement? Holder(XDocument? doc, XElement ph)
    {
        if (doc == null) return null;
        var same = doc.Descendants(P + "sp").Where(s => PhOf(s) is { } c && Role(c) == Role(ph)).ToList();
        return same.FirstOrDefault(s => (string?)PhOf(s)!.Attribute("idx") == (string?)ph.Attribute("idx")) ?? same.FirstOrDefault();
    }

    static XElement? PhOf(XElement shape) => shape.Elements().FirstOrDefault()?.Descendants(P + "ph").FirstOrDefault();

    static string Role(XElement ph) => (string?)ph.Attribute("type") switch
    {
        null or "obj" or "body" or "subTitle" => "body",
        "ctrTitle" or "title" => "title",
        var other => other,
    };

    static (double X, double Y, double W, double H)? Frame(XElement? el)
    {
        var xfrm = el?.Element(P + "spPr")?.Element(A + "xfrm") ?? el?.Element(P + "grpSpPr")?.Element(A + "xfrm") ?? el?.Element(P + "xfrm");
        var off = xfrm?.Element(A + "off");
        var ext = xfrm?.Element(A + "ext");
        if (Num(off?.Attribute("x")) is not double x || Num(off?.Attribute("y")) is not double y
            || Num(ext?.Attribute("cx")) is not double cx || Num(ext?.Attribute("cy")) is not double cy) return null;
        return (x / EmuPerPt, y / EmuPerPt, cx / EmuPerPt, cy / EmuPerPt);
    }

    static SkelItem Cell(ShapeBox b, Slide2D s)
    {
        double cw = s.Width / StyleMetrics.Cols, ch = s.Height / StyleMetrics.Rows;
        int x0 = Math.Clamp((int)Math.Floor(b.X / cw), 0, StyleMetrics.Cols - 1), y0 = Math.Clamp((int)Math.Floor(b.Y / ch), 0, StyleMetrics.Rows - 1);
        int x1 = Math.Clamp((int)Math.Ceiling(b.Right / cw), x0 + 1, StyleMetrics.Cols), y1 = Math.Clamp((int)Math.Ceiling(b.Bottom / ch), y0 + 1, StyleMetrics.Rows);
        return new SkelItem(b.Kind, x0, y0, x1 - x0, y1 - y0);
    }

    static double Dimension(XAttribute? a, double fallbackPt) => Num(a) is double v && v > 0 ? v / EmuPerPt : fallbackPt;

    static double? Num(XAttribute? a) =>
        a != null && double.TryParse(a.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && double.IsFinite(v) ? v : null;

    /// <summary>Cached XML parts and relationship lookup over one open package.</summary>
    sealed class Pkg(ZipArchive zip)
    {
        readonly Dictionary<string, XDocument?> cache = new();

        public XDocument? Xml(string part)
        {
            if (cache.TryGetValue(part, out var cached)) return cached;
            var entry = zip.GetEntry(part);
            if (entry == null) return cache[part] = null;
            if (entry.Length > MaxPartBytes) throw new InvalidDataException("part too large");
            using var stream = entry.Open();
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            return cache[part] = XDocument.Load(reader);
        }

        public Dictionary<string, (string Target, string Type)> Rels(string part)
        {
            string dir = part[..(part.LastIndexOf('/') + 1)];
            var map = new Dictionary<string, (string, string)>();
            if (Xml(dir + "_rels/" + part[dir.Length..] + ".rels") is not { } doc) return map;
            foreach (var rel in doc.Descendants(PackageRels + "Relationship"))
                if ((string?)rel.Attribute("TargetMode") != "External" && (string?)rel.Attribute("Id") is { } id && (string?)rel.Attribute("Target") is { } target)
                    map[id] = (Resolve(dir, target), (string?)rel.Attribute("Type") ?? "");
            return map;
        }

        public XDocument? DefaultTheme()
        {
            foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("ppt/theme/theme", StringComparison.Ordinal)
                         && e.FullName.EndsWith(".xml", StringComparison.Ordinal)).OrderBy(e => e.FullName, StringComparer.Ordinal))
            {
                try
                {
                    if (Xml(entry.FullName) is { } doc && doc.Descendants(A + "fontScheme").Any()) return doc;
                }
                catch (Exception e) when (e is XmlException or InvalidDataException) { }
            }
            return null;
        }

        /// <summary>Optional layout, master, or theme. An unreadable part only costs inherited defaults.</summary>
        public (string Part, XDocument Doc)? Related(string part, string typeSuffix)
        {
            foreach (var rel in Rels(part).Values.Where(r => r.Type.EndsWith(typeSuffix, StringComparison.Ordinal)))
            {
                try { if (Xml(rel.Target) is { } doc) return (rel.Target, doc); }
                catch (Exception e) when (e is XmlException or InvalidDataException) { }
            }
            return null;
        }

        static string Resolve(string dir, string target)
        {
            var parts = new List<string>();
            foreach (var segment in (target.StartsWith('/') ? target[1..] : dir + target).Split('/'))
            {
                if (segment == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
                else if (segment is not ("." or "")) parts.Add(segment);
            }
            return string.Join('/', parts);
        }
    }
}
