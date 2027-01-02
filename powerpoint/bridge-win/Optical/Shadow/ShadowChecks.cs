// Offline checks for ShadowDeck on synthetic decks built with ZipArchive. No PowerPoint, no COM.
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

internal static class ShadowChecks
{
    const string Ns = "xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'";
    const string RelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    static int count;

    /// <summary>Returns the number of checks that passed; throws on the first failure.</summary>
    public static int Run()
    {
        count = 0;
        var dir = Path.Combine(Path.GetTempPath(), "shadow-checks-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            Reads(dir);
            Writes(dir);
            Rejections(dir);
        }
        finally { Directory.Delete(dir, true); }
        return count;
    }

    static void Reads(string dir)
    {
        var deck = Path.Combine(dir, "reads.pptx");
        BuildDeck(deck);
        var s1 = ShadowDeck.ReadSlide(deck, 1, out int unresolved);
        var s2 = ShadowDeck.ReadSlide(deck, 2);

        // sldIdLst puts the file named slide2.xml first and slide1.xml second.
        Expect(s1.Boxes.Count == 10 && s2.Boxes.Count == 1, "slide order follows sldIdLst, not file names");
        Expect(s2.Boxes[0].Id == 2 && s2.Boxes[0].TextChars == "SENTINEL second".Length, "second slide is the renamed slide1.xml");
        Expect(s1.Width == 720 && s1.Height == 405, "sldSz EMU converts to points");
        Expect(ShadowDeck.ReadSlide(deck, 1).Boxes.SequenceEqual(s1.Boxes), "two-argument overload matches the out overload");

        var title = Box(s1, 2);
        Expect(title.Kind == "title" && Near(title, 36, 18, 648, 72), "title inherits from master when the layout has no xfrm");
        Expect(title.FontPt == 40 && title.TextChars == "SENTINEL title".Length, "title font from rPr sz and text length");
        var body = Box(s1, 3);
        Expect(body.Kind == "body" && Near(body, 36, 108, 648, 252), "body inherits from the layout placeholder, not the master");
        Expect(body.FontPt == 20, "font falls back to defRPr when runs carry no sz");
        var text = Box(s1, 4);
        Expect(text.Kind == "text" && Near(text, 72, 36, 288, 72) && !text.Locked, "own xfrm wins and a text box stays editable");
        Expect(text.FontPt == 24 && text.TextChars == PlanOps.CountText("SENTINEL text\v \r\ntail") && text.TextLineCount == 3, "multiline text measures paragraph and soft breaks separately from characters");
        var number = Box(s1, 12);
        Expect(Near(number, 516, 378, 168, 21.6), "placeholder missing from the layout inherits from the master by type");
        var picture = Box(s1, 5);
        Expect(picture.Kind == "picture" && Near(picture, 0, 0, 100, 50) && picture.FontPt == 0, "picture kind and no font");
        Expect(Box(s1, 6).Kind == "chart" && Near(Box(s1, 6), 200, 100, 400, 200), "graphicFrame with a chart reads p:xfrm");
        Expect(Box(s1, 7).Kind == "table" && Box(s1, 7).TextChars == 0, "table text remains in native cells outside top-level text metrics");
        Expect(Box(s1, 13).Kind == "shape" && Box(s1, 13).FontPt == 0, "shape without text body");
        Expect(Box(s1, 8).Locked && Box(s1, 10).Locked, "groups and rotated shapes are locked");
        Expect(s1.Boxes.Count(b => b.Locked) == 2, "nothing else is locked");
        Expect(unresolved == 1 && s1.Boxes.All(b => b.Id != 11), "shape without any geometry is skipped and counted");
        Expect(s1.Boxes.All(b => b.Id != 9), "group children are not top-level shapes");
    }

    static void Writes(string dir)
    {
        var deck = Path.Combine(dir, "writes.pptx");
        BuildDeck(deck);
        var entriesBefore = Entries(deck);
        var before = ShadowDeck.ReadSlide(deck, 1);
        var plan = new Plan([
            new Move(2, 50, 20, 600, 60, 36),         // inherited title: a:xfrm is created
            new Move(4, 100.25, 120.5, 200, 40, 30),  // own xfrm plus font on every run
            new Move(6, 210, 150, 300, 180, 0),       // graphicFrame p:xfrm
            new Move(12, 500, 380, 150, 20, 0),       // master-inherited placeholder
        ]);

        ShadowDeck.ApplyPlan(deck, 1, plan);
        var after = ShadowDeck.ReadSlide(deck, 1);
        foreach (var m in plan.Moves)
        {
            var b = Box(after, m.Id);
            Expect(Near(b, m.X, m.Y, m.W, m.H), $"round trip geometry of shape {m.Id}");
        }
        Expect(Box(after, 2).FontPt == 36 && Box(after, 4).FontPt == 30, "font plan reads back");
        Expect(Box(after, 12).FontPt == Box(before, 12).FontPt && Box(after, 6).FontPt == Box(before, 6).FontPt, "FontPt 0 leaves fonts untouched");
        Expect(after.Boxes.Where(b => plan.Moves.All(m => m.Id != b.Id)).SequenceEqual(before.Boxes.Where(b => plan.Moves.All(m => m.Id != b.Id))), "shapes outside the plan are unchanged");

        var slideXml = Text(deck, "ppt/slides/slide2.xml");
        var edited = XDocument.Parse(slideXml).Descendants(P + "sp")
            .Single(sp => (string?)sp.Element(P + "nvSpPr")!.Element(P + "cNvPr")!.Attribute("id") == "4")
            .Descendants(A + "r").ToList();
        Expect(edited.Count == 3 && edited.All(r => (string?)r.Element(A + "rPr")?.Attribute("sz") == "3000"), "sz set on every run, created where missing");
        Expect(edited[2].Element(A + "rPr")!.Attribute("lang")?.Value == "en-US", "existing run attributes survive");
        Expect(slideXml.Contains("SENTINEL text") && slideXml.Contains("<a:t> </a:t>"), "text and whitespace-only runs survive");
        Expect(slideXml.Contains("urn:shadow:ext") && slideXml.Contains("p14:creationId") && slideXml.Contains("xmlns:p14="), "extLst and its namespaces survive");

        var entriesAfter = Entries(deck);
        Expect(entriesAfter.Select(e => e.Name).SequenceEqual(entriesBefore.Select(e => e.Name)), "same entries in the same order");
        Expect(entriesAfter.Where(e => e.Name != "ppt/slides/slide2.xml").SequenceEqual(entriesBefore.Where(e => e.Name != "ppt/slides/slide2.xml"), EntryComparer.Instance), "every other entry is byte-identical");
        Expect(Text(deck, "ppt/notesSlides/notesSlide1.xml").Contains("SENTINEL notes"), "speaker notes untouched");
        Expect(Directory.GetFiles(dir, "*.tmp").Length == 0, "no temp file left behind");

        // Second slide: only its own entry may change, the first slide's stays byte-identical.
        var second = Path.Combine(dir, "second.pptx");
        BuildDeck(second);
        var secondBefore = Entries(second);
        ShadowDeck.ApplyPlan(second, 2, new Plan([new Move(2, 10, 11, 120, 30, 16)]));
        var secondAfter = Entries(second);
        Expect(Near(Box(ShadowDeck.ReadSlide(second, 2), 2), 10, 11, 120, 30) && ShadowDeck.ReadSlide(second, 2).Boxes[0].FontPt == 16, "second slide plan applies");
        Expect(Pairs(secondBefore, secondAfter).Where(p => !EntryComparer.Instance.Equals(p.Item1, p.Item2)).Select(p => p.Item1.Name).SequenceEqual(["ppt/slides/slide1.xml"]), "only the targeted slide entry changed");

        var untouched = File.ReadAllBytes(second);
        ShadowDeck.ApplyPlan(second, 1, Plan.Empty);
        Expect(File.ReadAllBytes(second).SequenceEqual(untouched), "empty plan leaves the file alone");
    }

    static void Rejections(string dir)
    {
        var deck = Path.Combine(dir, "reject.pptx");
        BuildDeck(deck);
        var bytes = File.ReadAllBytes(deck);
        void Rejected(string what, params Move[] moves)
        {
            Throws<ArgumentException>(() => ShadowDeck.ApplyPlan(deck, 1, new Plan(moves)), what);
            Expect(File.ReadAllBytes(deck).SequenceEqual(bytes), what + " leaves the file bytes unchanged");
        }
        Rejected("unknown id", new Move(999, 0, 0, 10, 10, 0));
        Rejected("valid move followed by an unknown id", new Move(4, 1, 1, 50, 50, 20), new Move(999, 0, 0, 10, 10, 0));
        Rejected("group target", new Move(8, 0, 0, 10, 10, 0));
        Rejected("group child is not addressable", new Move(9, 0, 0, 10, 10, 0));
        Rejected("rotated target", new Move(10, 0, 0, 10, 10, 0));
        Rejected("shape without geometry", new Move(11, 0, 0, 10, 10, 0));
        Rejected("NaN geometry", new Move(4, double.NaN, 0, 10, 10, 0));

        Throws<ArgumentOutOfRangeException>(() => ShadowDeck.ReadSlide(deck, 0), "slide index 0");
        Throws<ArgumentOutOfRangeException>(() => ShadowDeck.ReadSlide(deck, 3), "slide index past the end");
        Throws<ArgumentOutOfRangeException>(() => ShadowDeck.ApplyPlan(deck, 3, Plan.Empty), "apply to slide past the end");

        var junk = Path.Combine(dir, "junk.pptx");
        File.WriteAllText(junk, "this is not a zip archive");
        Throws<FormatException>(() => ShadowDeck.ReadSlide(junk, 1), "non-zip read");
        Throws<FormatException>(() => ShadowDeck.ApplyPlan(junk, 1, Plan.Empty), "non-zip apply");
        Expect(File.ReadAllText(junk) == "this is not a zip archive" && Directory.GetFiles(dir, "*.tmp").Length == 0, "non-zip file is untouched");
    }

    // ---- synthetic deck ----

    static void BuildDeck(string path)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Add(string name, string text)
        {
            using var w = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
            w.Write(text);
        }
        string Rels(params (string Id, string Type, string Target)[] rels) =>
            "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"
            + string.Concat(rels.Select(r => $"<Relationship Id='{r.Id}' Type='{RelType}{r.Type}' Target='{r.Target}'/>")) + "</Relationships>";

        Add("[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='xml' ContentType='application/xml'/></Types>");
        Add("_rels/.rels", Rels(("rId1", "officeDocument", "ppt/presentation.xml")));
        Add("ppt/presentation.xml", $"""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <p:presentation {Ns}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="300" r:id="rId9"/><p:sldId id="256" r:id="rId5"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/></p:presentation>
            """);
        // rId9 is relative, rId5 absolute; neither id nor target order matches the file names.
        Add("ppt/_rels/presentation.xml.rels", Rels(("rId1", "slideMaster", "slideMasters/slideMaster1.xml"), ("rId9", "slide", "slides/slide2.xml"), ("rId5", "slide", "/ppt/slides/slide1.xml")));

        Add("ppt/slides/slide1.xml", Slide(Sp(2, "<p:ph type='title'/>", "", Para(Run("SENTINEL second")))));
        Add("ppt/slides/_rels/slide1.xml.rels", Rels(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")));

        var richShapes =
            Sp(2, "<p:ph type='title'/>", "", Para(Run("SENTINEL title", "<a:rPr lang='en-US' sz='4000'/>")))
            + Sp(3, "<p:ph type='body' idx='1'/>", "", "<a:lstStyle><a:lvl1pPr><a:defRPr sz='2000'/></a:lvl1pPr></a:lstStyle>" + Para(Run("SENTINEL body")))
            + Sp(4, "", Xfrm(914400, 457200, 3657600, 914400) + "<a:prstGeom prst='rect'><a:avLst/></a:prstGeom><a:extLst><a:ext uri='urn:shadow:ext'><sd:mark xmlns:sd='urn:shadow' val='keep'/></a:ext></a:extLst>",
                Para(Run("SENTINEL text", "<a:rPr lang='en-US' sz='2400'/>") + "<a:br/>" + Run(" ")) + Para(Run("tail", "<a:rPr lang='en-US' sz='1100'/>")))
            + $"<p:pic><p:nvPicPr><p:cNvPr id='5' name='Pic'/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed='rId3'/></p:blipFill><p:spPr>{Xfrm(0, 0, 1270000, 635000)}</p:spPr></p:pic>"
            + Frame(6, Xfrm(2540000, 1270000, 5080000, 2540000, "p:"), "<a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/chart'><c:chart xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart' r:id='rId4'/></a:graphicData>")
            + Frame(7, Xfrm(0, 3810000, 3810000, 635000, "p:"), "<a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/table'><a:tbl><a:tblGrid/><a:tr h='370840'><a:tc><a:txBody><a:bodyPr/>" + Para(Run("cell", "<a:rPr sz='1400'/>")) + "</a:txBody></a:tc></a:tr></a:tbl></a:graphicData>")
            + $"<p:grpSp><p:nvGrpSpPr><p:cNvPr id='8' name='Group'/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>{Xfrm(0, 0, 635000, 635000).Replace("</a:xfrm>", "<a:chOff x='0' y='0'/><a:chExt cx='635000' cy='635000'/></a:xfrm>")}</p:grpSpPr>"
            + Sp(9, "", Xfrm(0, 0, 100, 100), null) + "</p:grpSp>"
            + Sp(10, "", Xfrm(0, 0, 635000, 635000).Replace("<a:xfrm>", "<a:xfrm rot='5400000'>"), null)
            + Sp(11, "", "", null)
            + Sp(12, "<p:ph type='sldNum' sz='quarter' idx='12'/>", "", "<a:p><a:fld id='f1' type='slidenum'><a:rPr lang='en-US'/><a:t>1</a:t></a:fld></a:p>")
            + Sp(13, "", Xfrm(1270000, 1270000, 635000, 635000), null);
        const string creationId = "<p:extLst><p:ext uri='urn:shadow:slide'><p14:creationId xmlns:p14='http://schemas.microsoft.com/office/powerpoint/2010/main' val='42'/></p:ext></p:extLst>";
        Add("ppt/slides/slide2.xml", Slide(richShapes, creationId));
        Add("ppt/slides/_rels/slide2.xml.rels", Rels(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"), ("rId2", "notesSlide", "../notesSlides/notesSlide1.xml"), ("rId3", "image", "../media/image1.png"), ("rId4", "chart", "../charts/chart1.xml")));

        Add("ppt/slideLayouts/slideLayout1.xml", $"<p:sldLayout {Ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id='1' name=''/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"
            + Sp(2, "<p:ph type='title'/>", "", null) + Sp(3, "<p:ph type='body' idx='1'/>", Xfrm(457200, 1371600, 8229600, 3200400), null) + "</p:spTree></p:cSld></p:sldLayout>");
        Add("ppt/slideLayouts/_rels/slideLayout1.xml.rels", Rels(("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")));
        Add("ppt/slideMasters/slideMaster1.xml", $"<p:sldMaster {Ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id='1' name=''/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"
            + Sp(2, "<p:ph type='title'/>", Xfrm(457200, 228600, 8229600, 914400), null)
            + Sp(3, "<p:ph type='body' idx='1'/>", Xfrm(0, 0, 1270000, 1270000), null)
            + Sp(4, "<p:ph type='sldNum' sz='quarter' idx='4'/>", Xfrm(6553200, 4800600, 2133600, 274320), null) + "</p:spTree></p:cSld></p:sldMaster>");

        Add("ppt/notesSlides/notesSlide1.xml", $"<p:notes {Ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id='1' name=''/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"
            + Sp(2, "<p:ph type='body' idx='1'/>", "", Para(Run("SENTINEL notes"))) + "</p:spTree></p:cSld></p:notes>");
        using (var image = zip.CreateEntry("ppt/media/image1.png").Open())
            image.Write(Enumerable.Range(0, 1024).Select(i => (byte)(i * 7)).ToArray());
        Add("docProps/app.xml", "<Properties xmlns='http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'><Slides>2</Slides></Properties>");
    }

    static string Slide(string shapes, string extra = "") => $"""
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <p:sld {Ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree>{extra}</p:cSld></p:sld>
        """;

    static string Xfrm(long x, long y, long cx, long cy, string prefix = "a:") =>
        $"<{prefix}xfrm><a:off x='{x}' y='{y}'/><a:ext cx='{cx}' cy='{cy}'/></{prefix}xfrm>";

    static string Sp(int id, string ph, string spPr, string? txBody) =>
        $"<p:sp><p:nvSpPr><p:cNvPr id='{id}' name='S{id}'/><p:cNvSpPr/><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr>{spPr}</p:spPr>"
        + (txBody == null ? "" : $"<p:txBody>{(txBody.StartsWith("<a:lstStyle") ? "<a:bodyPr/>" : "<a:bodyPr/><a:lstStyle/>")}{txBody}</p:txBody>") + "</p:sp>";

    static string Frame(int id, string xfrm, string graphicData) =>
        $"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id='{id}' name='F{id}'/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>{xfrm}<a:graphic>{graphicData}</a:graphic></p:graphicFrame>";

    static string Para(string runs) => $"<a:p>{runs}</a:p>";
    static string Run(string text, string props = "") => $"<a:r>{props}<a:t>{text}</a:t></a:r>";

    // ---- helpers ----

    static ShapeBox Box(Slide2D slide, int id) => slide.Boxes.Single(b => b.Id == id);

    static bool Near(ShapeBox b, double x, double y, double w, double h) =>
        Math.Abs(b.X - x) < 0.01 && Math.Abs(b.Y - y) < 0.01 && Math.Abs(b.W - w) < 0.01 && Math.Abs(b.H - h) < 0.01;

    static List<(string Name, byte[] Bytes)> Entries(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        return zip.Entries.Select(e =>
        {
            using var s = e.Open();
            using var m = new MemoryStream();
            s.CopyTo(m);
            return (e.FullName, m.ToArray());
        }).ToList();
    }

    static string Text(string path, string entry) => Encoding.UTF8.GetString(Entries(path).Single(e => e.Name == entry).Bytes);

    static IEnumerable<((string Name, byte[] Bytes), (string Name, byte[] Bytes))> Pairs(List<(string Name, byte[] Bytes)> a, List<(string Name, byte[] Bytes)> b) => a.Zip(b);

    sealed class EntryComparer : IEqualityComparer<(string Name, byte[] Bytes)>
    {
        public static readonly EntryComparer Instance = new();
        public bool Equals((string Name, byte[] Bytes) x, (string Name, byte[] Bytes) y) => x.Name == y.Name && x.Bytes.AsSpan().SequenceEqual(y.Bytes);
        public int GetHashCode((string Name, byte[] Bytes) e) => e.Name.GetHashCode();
    }

    static void Expect(bool ok, string what)
    {
        if (!ok) throw new InvalidOperationException("ShadowChecks failed: " + what);
        count++;
    }

    static void Throws<T>(Action act, string what) where T : Exception
    {
        try { act(); }
        catch (T) { count++; return; }
        catch (Exception e) { throw new InvalidOperationException($"ShadowChecks failed: {what}: expected {typeof(T).Name}, got {e.GetType().Name}", e); }
        throw new InvalidOperationException($"ShadowChecks failed: {what}: expected {typeof(T).Name}, nothing thrown");
    }
}
