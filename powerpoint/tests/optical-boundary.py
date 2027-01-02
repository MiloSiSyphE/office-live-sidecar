"""Architecture guard: everything under bridge-win/Optical and bridge-win/Security must stay COM-free.

COM may only appear in bridge-win/OpticalHost.cs (SaveCopyAs, off-screen export, one-shot write-back).
Comments and string literals are stripped first so prose cannot trip or hide the check.
"""
import re
import sys
from pathlib import Path

root = Path(__file__).resolve().parents[1] / "bridge-win"
FORBIDDEN = [
    r"\bdynamic\b", r"System\.Runtime\.InteropServices", r"\bCOMException\b", r"\bMarshal\.",
    r"\bDllImport\b", r"\bOffice\s*\.", r"\bOpticalHost\b", r"\bGetActiveObject\b", r"\bProgram\s*\.OnSta\b",
    r"PowerPoint\.Application", r"\bSession\s*\.",
]
TOKEN = re.compile(r'"""(?:.|\n)*?"""|@"(?:[^"]|"")*"|"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])\'|//[^\n]*|/\*(?:.|\n)*?\*/')


def strip(text: str) -> str:
    return TOKEN.sub(lambda m: "\n" * m.group(0).count("\n"), text)


def main() -> int:
    files = sorted((root / "Optical").rglob("*.cs")) + sorted((root / "Security").rglob("*.cs"))
    assert files, "bridge-win/Optical and Security have no sources"
    bad = []
    for path in files:
        code = strip(path.read_text(encoding="utf-8"))
        for pattern in FORBIDDEN:
            for m in re.finditer(pattern, code):
                bad.append(f"{path.relative_to(root)}:{code[:m.start()].count(chr(10)) + 1}: {m.group(0)}")
    host = strip((root / "OpticalHost.cs").read_text(encoding="utf-8"))
    # The thin boundary must implement exactly the three interfaces and nothing else of substance.
    for iface in ("IShadowCloner", "ISlideRenderer", "ISlideWriter"):
        assert re.search(rf":\s*{iface}\b", host), f"OpticalHost does not implement {iface}"
    assert host.count("SaveCopyAs") == 1 and host.count(".Export(") == 1, "unexpected COM surface in OpticalHost"
    if bad:
        print("COM leaked into the COM-free layer:", *bad, sep="\n  ")
        return 1
    print(f"COM-free boundary verified: {len(files)} files under Optical/ and Security/, COM confined to OpticalHost.cs")
    return 0


if __name__ == "__main__":
    sys.exit(main())
