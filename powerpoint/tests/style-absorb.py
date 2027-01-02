"""Offline Layer 1 regression: real dotnet process, synthetic decks, no model, no Office.

Proves the Style Profile is built from statistics only: no slide text, notes, shape names or file paths
reach the output, and the LLM-free path is flagged llmSynthesized=false.
"""
import json
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

root = Path(__file__).resolve().parents[1]
app = Path(sys.argv[1]) if len(sys.argv) > 1 else root / "bridge-win/bin/Debug/net8.0/PowerPointComBridge.dll"
NS = ("xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' "
      "xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' "
      "xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'")
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
SENTINELS = ["SECRET-BODY-7731", "SECRET-NOTES-4410", "SECRET-NAME-9921", "SECRET-ALT-1180"]


def deck(path: Path, margin: int, title_pt: int, body_pt: int, color: str, slides: int = 3) -> None:
    def sp(i, x, y, w, h, pt, text, ph="", fonts="", adj=""):
        return (f"<p:sp><p:nvSpPr><p:cNvPr id='{i}' name='{SENTINELS[2]}' descr='{SENTINELS[3]}'/><p:cNvSpPr/><p:nvPr>{ph}</p:nvPr></p:nvSpPr>"
                f"<p:spPr><a:xfrm><a:off x='{x * 12700}' y='{y * 12700}'/><a:ext cx='{w * 12700}' cy='{h * 12700}'/></a:xfrm>"
                f"<a:prstGeom prst='roundRect'><a:avLst>{adj}</a:avLst></a:prstGeom>"
                f"<a:solidFill><a:srgbClr val='{color}'/></a:solidFill></p:spPr>"
                f"<p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz='{pt * 100}'>{fonts}</a:rPr><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>")
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='xml' ContentType='application/xml'/></Types>")
        ids = "".join(f"<p:sldId id='{256 + n}' r:id='rId{n + 1}'/>" for n in range(slides))
        z.writestr("ppt/presentation.xml", f"<p:presentation {NS}><p:sldIdLst>{ids}</p:sldIdLst><p:sldSz cx='9144000' cy='5143500'/></p:presentation>")
        z.writestr("ppt/_rels/presentation.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"
                   + "".join(f"<Relationship Id='rId{n + 1}' Type='{REL}slide' Target='slides/slide{n + 1}.xml'/>" for n in range(slides)) + "</Relationships>")
        z.writestr("ppt/theme/theme1.xml", f"<a:theme {NS}><a:themeElements><a:fontScheme>"
                   "<a:majorFont><a:latin typeface='Theme Display'/><a:ea typeface='主题标题'/></a:majorFont>"
                   "<a:minorFont><a:latin typeface='Theme Text'/><a:ea typeface='主题正文'/></a:minorFont>"
                   "</a:fontScheme></a:themeElements></a:theme>")
        for n in range(slides):
            body_fonts = "<a:latin typeface='Example Text'/><a:ea typeface='示例正文'/>" if n < 2 else ""
            body = sp(2, margin, margin + 70 + n * 5, 720 - 2 * margin, 200, body_pt, SENTINELS[0], fonts=body_fonts)
            title = sp(3, margin, margin, 720 - 2 * margin, 50, title_pt, "Title " + SENTINELS[0], "<p:ph type='title'/>",
                       "<a:latin typeface='Example Display'/><a:ea typeface='示例标题'/>", "<a:gd name='adj' fmla='val 20000'/>")
            z.writestr(f"ppt/slides/slide{n + 1}.xml", f"<p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id='1' name=''/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{title}{body}</p:spTree></p:cSld></p:sld>")
        z.writestr("ppt/notesSlides/notesSlide1.xml", f"<p:notes {NS}><a:t>{SENTINELS[1]}</a:t></p:notes>")
        z.writestr("docProps/core.xml", "<cp:coreProperties xmlns:cp='http://schemas.openxmlformats.org/package/2006/metadata/core-properties'><dc:title xmlns:dc='http://purl.org/dc/elements/1.1/'>SECRET-TITLE-5521</dc:title></cp:coreProperties>")


with tempfile.TemporaryDirectory() as tmp:
    tmp = Path(tmp)
    decks = []
    for i, (margin, tpt, bpt, color) in enumerate([(36, 32, 18, "365ACB"), (40, 34, 20, "365ACB"), (38, 30, 18, "576778")]):
        path = tmp / f"reference-{i}-private-client.pptx"
        deck(path, margin, tpt, bpt, color)
        decks.append(path)
    out = tmp / "profile.json"
    cmd = ["dotnet", str(app), "--style-absorb", str(out), *map(str, decks)] if app.suffix == ".dll" else [str(app), "--style-absorb", str(out), *map(str, decks)]
    done = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
    assert done.returncode == 0, done.stdout + done.stderr
    raw = out.read_text(encoding="utf-8")
    profile = json.loads(raw)

    for secret in SENTINELS + ["SECRET-TITLE-5521", "private-client", "reference-0", str(tmp)]:
        assert secret not in raw, f"leaked into the Style Profile: {secret}"
    assert profile["schemaVersion"] == 1 and profile["version"] == 1
    assert profile["llmSynthesized"] is False and profile["semanticGuide"] is None, "no model was called, so no semantics"
    assert len(profile["sources"]) == 3 and all(set(s) <= {"hash8", "slides"} for s in profile["sources"])
    for name in ["marginLeft", "marginTop", "titleFontPt", "bodyFontPt", "whitespaceRatio", "objectGap"]:
        d = profile["metrics"][name]
        assert {"mean", "variance", "p10", "p50", "p90", "n", "confidence"} <= set(d), name
        assert d["p10"] <= d["p50"] <= d["p90"] and 0 <= d["confidence"] <= 1 and d["n"] >= 9, (name, d)
    assert 17 <= profile["metrics"]["bodyFontPt"]["mean"] <= 21 and 29 <= profile["metrics"]["titleFontPt"]["mean"] <= 35
    assert {p["rgb"] for p in profile["palette"]} >= {"#365ACB", "#576778"}
    assert subprocess.run(cmd[:-3] + [str(tmp / "missing.pptx")], capture_output=True, text=True, timeout=60).returncode == 1
    fonts = profile["fontFamily"]
    assert fonts["recommendedTitle"] == "Example Display" and fonts["recommendedBody"] == "Example Text"
    assert {i["family"]: i["count"] for i in fonts["titleFonts"]} == {"Example Display": 9, "示例标题": 9}
    assert {i["family"]: i["count"] for i in fonts["bodyFonts"]} == {"Example Text": 6, "示例正文": 6, "Theme Text": 3, "主题正文": 3}
    corners = profile["cornerRadius"]
    assert corners["n"] == 18 and corners["p10"] == 0.1667 and corners["p90"] == 0.2 and corners["p50"] == 0.1833
    print("Layer 1 offline: 3 synthetic decks -> distributions, palette, font families and roundRect radii, no text/name/path leakage, llmSynthesized=false")
