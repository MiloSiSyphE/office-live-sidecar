#!/usr/bin/env python3
"""Architecture guard: excel/bridge-win/Core must stay COM-free.

Core/ holds logic that must run and be testable without Excel, COM, Win32 or a desktop session.
The COM side (bridge-win/*.cs outside Core/ and checks/) may depend on Core; Core may never depend on it.

Comments and string literals are stripped with a small C# lexer first, so prose and messages can
neither trip nor hide a check. Code inside interpolation holes ($"{...}") is kept and scanned.

  python3 excel/scripts/com-boundary.py               # check the repository
  python3 excel/scripts/com-boundary.py --self-test   # prove the scanner flags every rule and ignores literals
"""
import re
import shutil
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1] / "bridge-win"

# rule name -> (regex over comment/string-free code, snippets that must trigger it).
# Every rule needs at least one snippet; --self-test fails otherwise, so a rule cannot be added unproven.
RULES = {
    "COMException": (r"\bCOMException\b", ["throw new COMException(\"x\", 1);"]),
    "Marshal.": (r"\bMarshal\s*\.", ["Marshal.ReleaseComObject(o);"]),
    "DllImport": (r"\b(?:DllImport|LibraryImport)\b", ["[DllImport(\"user32.dll\")] static extern bool F();",
                                                        "[LibraryImport(\"user32.dll\")] static partial bool F();"]),
    "ComImport": (r"\b(?:ComImport|ComVisible|ComInterfaceType|ComDefaultInterface|ClassInterface|InterfaceType)\b",
                  ["[ComImport] interface I {}", "[ComVisible(true)] class C {}"]),
    "GuidAttribute": (r"\bGuidAttribute\b|\[\s*(?:assembly\s*:\s*)?Guid\s*\(", ["[Guid(\"00000000-0000-0000-0000-000000000000\")] class C {}"]),
    "System.Runtime.InteropServices": (r"\bSystem\s*\.\s*Runtime\s*\.\s*InteropServices\b|\bInteropServices\b",
                                       ["using System.Runtime.InteropServices;", "var w = new System.Runtime.InteropServices.ErrorWrapper(1);"]),
    "dynamic": (r"\bdynamic\b", ["dynamic app = 1;"]),
    "ComScope": (r"\bComScope\b", ["using var scope = new ComScope();"]),
    "ExcelComClient": (r"\bExcelComClient\b", ["internal sealed partial class ExcelComClient {}", "ExcelComClient.Call(t, a);"]),
    "ExcelWindow": (r"\bExcelWindow\b", ["ExcelWindow.ProcessId(h);"]),
    "Com wrapper": (r"\bCom\b", ["Com sheet = null;", "var x = Com.Wrap(1);"]),
    "ROT/IBindCtx": (r"\b(?:IBindCtx|IMoniker|IRunningObjectTable|GetRunningObjectTable|CreateBindCtx)\b",
                     ["IBindCtx ctx = null;", "GetRunningObjectTable(0, out t);", "CreateBindCtx(0, out c);", "IMoniker m = null;"]),
    "COM activation": (r"\bActivator\s*\.\s*CreateInstance\b|\bGetTypeFromProgID\b|\bGetTypeFromCLSID\b|\bGetActiveObject\b|\bInvokeMember\b",
                       ["Activator.CreateInstance(t);", "Type.GetTypeFromProgID(\"Excel.Application\");", "o.GetType().InvokeMember(\"X\", f, null, o, null);",
                        "GetActiveObject(\"Excel.Application\");"]),
    "Win32": (r"\bMicrosoft\s*\.\s*Win32\b|\bRegistry\b|\bSupportedOSPlatform\b", ["using Microsoft.Win32;", "Registry.CurrentUser.Close();",
                                                                                    "[SupportedOSPlatform(\"windows\")] class C {}"]),
    "COM-side class": (r"\b(?:WorkbookAnchor|AnchorRegistration|AnchorDiagnostics|SelectionWatcher|McpStdioServer|HostMode)\b",
                       ["WorkbookAnchor.ActivateSheet(a, s);", "SelectionWatcher.Run();", "HostMode.RunHost(p, t);"]),
    "Program (only Program.Json allowed)": (r"\bProgram\s*\.\s*(?!Json\b)\w+", ["Program.Main(args);"]),
}
# A true dependency, not a forbidden API: Program.Json is just the shared serializer options (see report).
ALLOWED = {"Program.Json": "var o = Program.Json;"}

# Positive properties. Without these the scan could pass over an empty or moved-away tree.
REQUIRED_CORE_TYPES = ["BindingKey", "TurnJournal", "ReferencePlan", "ReferenceScope", "AdvancedSpec", "BatchRules",
                       "DashboardPlan", "DeclaredTarget", "WriteReadiness", "Tool", "Cell"]
REQUIRED_COM_TYPES = ["ExcelComClient", "ComScope", "Com", "WorkbookAnchor", "AnchorRegistration", "SelectionWatcher"]
# The scanner must see real COM on the COM side; a broken lexer that eats everything cannot satisfy this.
CANARIES = ["COMException", "Marshal.", "DllImport", "System.Runtime.InteropServices", "ComScope", "ExcelComClient", "Com wrapper"]

TOP_TYPE = re.compile(r"(?m)^(?:\[[^\]\n]*\]\s*)*(?:(?:public|internal|private|protected|static|sealed|abstract|partial|readonly|unsafe|file|ref)\s+)*"
                      r"(?:class|struct|interface|enum|record(?:\s+(?:struct|class))?)\s+([A-Za-z_]\w*)")


# ---------------------------------------------------------------- lexer
def strip(text: str) -> str:
    """Blank out comments, string/char literals and raw strings; keep interpolation-hole code. Line count is preserved."""
    return _lex(text, 0, False)[0]


def _lex(t: str, i: int, in_hole: bool):
    out, n, depth = [], len(t), 0
    while i < n:
        c = t[i]
        if c == "/" and t.startswith("//", i):
            j = t.find("\n", i)
            i = n if j < 0 else j
            out.append(" ")
        elif c == "/" and t.startswith("/*", i):
            j = t.find("*/", i + 2)
            j = n if j < 0 else j + 2
            out.append(" " + "\n" * t.count("\n", i, j))
            i = j
        elif c == "'":
            j = i + 1
            while j < n and t[j] not in "'\n":
                j += 2 if t[j] == "\\" else 1
            out.append("' '")
            i = j + 1
        elif c in '$@"' and (s := _string(t, i)) is not None:
            end, holes = s
            out.append('""')
            for h in holes:
                out.append(" " + h + " ")
            out.append("\n" * (t.count("\n", i, end) - sum(h.count("\n") for h in holes)))
            i = end
        elif in_hole and c == "{":
            depth += 1
            out.append(c)
            i += 1
        elif in_hole and c == "}":
            if depth == 0:
                return "".join(out), i + 1
            depth -= 1
            out.append(c)
            i += 1
        else:
            out.append(c)
            i += 1
    return "".join(out), n


def _string(t: str, i: int):
    """If a string literal starts at i return (end, [hole code]); otherwise None (e.g. an @identifier)."""
    n, j = len(t), i
    while j < n and t[j] in "$@":
        j += 1
    if j >= n or t[j] != '"':
        return None
    dollars, verbatim = t.count("$", i, j), "@" in t[i:j]
    q = 0
    while j + q < n and t[j + q] == '"':
        q += 1
    holes = []
    if q >= 3 and not verbatim:  # raw string literal
        term, k = '"' * q, j + q
        while k < n and not t.startswith(term, k):
            if dollars and t[k] == "{":
                r = 0
                while k + r < n and t[k + r] == "{":
                    r += 1
                if r >= dollars:
                    code, k = _lex(t, k + r, True)
                    holes.append(code)
                    k += dollars - 1
                    continue
                k += r
                continue
            k += 1
        return min(k + q, n), holes
    if q == 2 and not verbatim:
        return j + 2, holes
    k = j + 1
    while k < n:
        ch = t[k]
        if verbatim:
            if ch == '"':
                if t.startswith('""', k):
                    k += 2
                    continue
                break
        else:
            if ch == "\\":
                k += 2
                continue
            if ch in '"\n':
                break
        if dollars and ch == "{":
            if t.startswith("{{", k):
                k += 2
                continue
            code, k = _lex(t, k + 1, True)
            holes.append(code)
            continue
        k += 1
    return min(k + 1, n), holes


# ---------------------------------------------------------------- scanning
def read(path: Path) -> str:
    return path.read_text(encoding="utf-8-sig")


def scan_code(code: str):
    hits = []
    for name, (pattern, _) in RULES.items():
        for m in re.finditer(pattern, code):
            hits.append((name, code[: m.start()].count("\n") + 1, m.group(0)))
    return sorted(hits, key=lambda h: (h[1], h[0]))


def declared(code: str):
    return set(TOP_TYPE.findall(code))


def check_tree(bw: Path, required_core=REQUIRED_CORE_TYPES, required_com=REQUIRED_COM_TYPES, canaries=CANARIES, wiring=True):
    """Returns (problems, stats). Any problem is a failure."""
    problems = []
    core_files = sorted((bw / "Core").rglob("*.cs")) if (bw / "Core").is_dir() else []
    com_files = sorted(p for p in bw.glob("*.cs"))
    if not core_files:
        problems.append("Core/ has no .cs files (an empty Core would pass vacuously)")
    if not com_files:
        problems.append("COM side (bridge-win/*.cs) has no .cs files")
    core_code = {p: strip(read(p)) for p in core_files}
    com_code = {p: strip(read(p)) for p in com_files}
    lines = 0
    for path, code in core_code.items():
        lines += sum(1 for l in code.splitlines() if l.strip())
        if not code.strip():
            problems.append(f"Core/{path.relative_to(bw / 'Core').as_posix()} is empty after stripping comments")
        for name, line, text in scan_code(code):
            problems.append(f"Core/{path.relative_to(bw / 'Core').as_posix()}:{line}: {name}: {text.strip()}")
    core_types = set().union(*map(declared, core_code.values())) if core_code else set()
    com_types = set().union(*map(declared, com_code.values())) if com_code else set()
    for need in required_core:
        if need not in core_types:
            problems.append(f"required type {need} is not declared under Core/")
    for need in required_com:
        if need not in com_types:
            problems.append(f"required COM-side type {need} is not declared outside Core/")
    # Dependency direction: Core may not name a type that only the COM side declares.
    com_only = (com_types - core_types) - {"Program"}
    for path, code in core_code.items():
        for name in sorted(com_only):
            for m in re.finditer(rf"\b{re.escape(name)}\b", code):
                problems.append(f"Core/{path.relative_to(bw / 'Core').as_posix()}:{code[: m.start()].count(chr(10)) + 1}: "
                                f"depends on COM-side type {name}")
    seen = {name for code in com_code.values() for name, _, _ in scan_code(code)}
    for canary in canaries:
        if canary not in seen:
            problems.append(f"canary {canary!r} never seen on the COM side: the scanner is not looking at real code")
    if wiring:
        checks = bw / "checks" / "BridgeChecks.csproj"
        if not checks.is_file() or "../Core/**/*.cs" not in read(checks):
            problems.append("checks/BridgeChecks.csproj must compile ../Core/**/*.cs")
        main = bw / "ExcelComBridge.csproj"
        if not main.is_file() or re.search(r'Compile\s+Remove="[^"]*Core', read(main)):
            problems.append("ExcelComBridge.csproj must not remove Core from compilation")
    stats = dict(core=len(core_files), core_lines=lines, com=len(com_files), rules=len(RULES))
    return problems, stats


# ---------------------------------------------------------------- self-test
def _wrap_variants(snippet: str):
    """Forms in which a forbidden snippet is inert text."""
    esc = snippet.replace("\\", "\\\\").replace('"', '\\"')
    ver = snippet.replace('"', '""')
    braces = snippet.replace("{", "{{").replace("}", "}}")
    return {
        "line comment": f"// {snippet}\nint ok = 1;",
        "doc comment": f"/// {snippet}\nint ok = 1;",
        "block comment": f"/* {snippet}\n   {snippet} */ int ok = 1;",
        "string": f'string s = "{esc}";',
        "verbatim string": f'string s = @"{ver}\n{ver}";',
        "raw string": f'string s = """"\n{snippet}\n"""";',
        "interpolated text": f'string s = $"{braces} {{1}}";',
        "verbatim interpolated": f'string s = $@"{ver.replace("{", "{{").replace("}", "}}")} {{1}}";',
        "nested literal in hole": f'string s = $"{{(x ? "a" : "b")}} {braces}";',
        "char literal then string": f'char c = \'"\'; string s = "{esc}";',
    }


def self_test() -> int:
    failures, proven = [], 0

    def expect(ok, message):
        if not ok:
            failures.append(message)

    for name, (pattern, samples) in RULES.items():
        expect(samples, f"rule {name} has no sample snippet")
        for snippet in samples:
            hit = [h for h in scan_code(strip(f"class T {{ void M() {{\n{snippet}\n}} }}")) if h[0] == name]
            expect(hit and hit[0][1] == 2, f"rule {name} did not flag {snippet!r} (or gave the wrong line)")
            proven += bool(hit)
            for label, text in _wrap_variants(snippet).items():
                stray = scan_code(strip(text))
                expect(not stray, f"rule {name}: {label} around {snippet!r} was not ignored: {stray}")
    for label, snippet in ALLOWED.items():
        expect(not scan_code(strip(snippet)), f"allowed usage {label} was flagged")
    # Code inside an interpolation hole is real code.
    hole = scan_code(strip('var s = $"x {Marshal.ReleaseComObject(o)} y {(a ? "b" : "c")}";'))
    expect([h[0] for h in hole] == ["Marshal."], f"interpolation hole not scanned: {hole}")
    # Line numbers survive multi-line literals.
    late = scan_code(strip('/*\n\n*/ var a = @"\nCOMException\n";\nthrow new COMException("e");'))
    expect(late == [("COMException", 6, "COMException")], f"wrong line tracking: {late}")

    with tempfile.TemporaryDirectory() as tmp:
        bw = Path(tmp) / "bridge-win"
        (bw / "Core").mkdir(parents=True)
        (bw / "checks").mkdir()

        def tree(core: dict, com: dict, checks_csproj="<Compile Include=\"../Core/**/*.cs\" />", main_csproj="<Project/>"):
            shutil.rmtree(bw, ignore_errors=True)
            (bw / "Core").mkdir(parents=True)
            (bw / "checks").mkdir()
            for name, body in core.items():
                (bw / "Core" / name).write_text(body, encoding="utf-8")
            for name, body in com.items():
                (bw / name).write_text(body, encoding="utf-8")
            (bw / "checks" / "BridgeChecks.csproj").write_text(checks_csproj, encoding="utf-8")
            (bw / "ExcelComBridge.csproj").write_text(main_csproj, encoding="utf-8")

        loose = dict(required_core=(), required_com=(), canaries=())
        good_core = {"A.cs": "namespace X;\nclass Shared { }\n"}
        good_com = {"B.cs": "namespace X;\nclass Shared { }\nclass ComOnly { void M() { throw new COMException(\"x\"); } }\n"}
        tree(good_core, good_com)
        problems, stats = check_tree(bw, **loose)
        expect(not problems, f"clean synthetic tree failed: {problems}")
        # Core may share a partial type with the COM side, but not name a COM-only one.
        tree({"A.cs": "class Shared { ComOnly c; }\n"}, good_com)
        expect(any("depends on COM-side type ComOnly" in p for p in check_tree(bw, **loose)[0]), "COM-only type reference not flagged")
        # Vacuity: each of these must fail loudly.
        tree({}, good_com)
        expect(any("Core/ has no .cs" in p for p in check_tree(bw, **loose)[0]), "empty Core passed")
        tree(good_core, {})
        expect(any("COM side" in p for p in check_tree(bw, **loose)[0]), "empty COM side passed")
        tree({"A.cs": "// only a comment\n"}, good_com)
        expect(any("is empty after stripping" in p for p in check_tree(bw, **loose)[0]), "comment-only Core file passed")
        tree(good_core, {"B.cs": "class Plain { }\n"})
        expect(any("canary" in p for p in check_tree(bw, required_core=(), required_com=(), canaries=["COMException"])[0]),
               "missing canary passed")
        tree(good_core, good_com)
        expect(any("required type Missing" in p for p in check_tree(bw, required_core=["Missing"], required_com=(), canaries=())[0]),
               "missing required Core type passed")
        expect(any("required COM-side type Missing" in p for p in check_tree(bw, required_core=(), required_com=["Missing"], canaries=())[0]),
               "missing required COM type passed")
        tree(good_core, good_com, checks_csproj="<Project/>")
        expect(any("BridgeChecks.csproj" in p for p in check_tree(bw, **loose)[0]), "unwired BridgeChecks.csproj passed")
        tree(good_core, good_com, main_csproj='<Compile Remove="Core/**/*.cs" />')
        expect(any("must not remove Core" in p for p in check_tree(bw, **loose)[0]), "Core removed from the build passed")

    # Mutation on the real tree: it must pass untouched, and fail once each forbidden snippet is injected into real Core code.
    mutated = 0
    if (ROOT / "Core").is_dir():
        baseline, _ = check_tree(ROOT)
        expect(not baseline, f"real tree does not pass before mutation: {baseline[:3]}")
        with tempfile.TemporaryDirectory() as tmp:
            copy = Path(tmp) / "bridge-win"
            shutil.copytree(ROOT, copy, ignore=shutil.ignore_patterns("bin", "obj"))
            victim = sorted((copy / "Core").glob("*.cs"))[0]
            original = victim.read_text(encoding="utf-8")
            for name, (_, samples) in RULES.items():
                for snippet in samples:
                    victim.write_text(original + f"\nclass Mutant {{ void M() {{\n{snippet}\n}} }}\n", encoding="utf-8")
                    flagged = [p for p in check_tree(copy)[0] if f": {name}:" in p]
                    expect(flagged, f"mutation {snippet!r} was not flagged by rule {name} in real Core")
                    mutated += 1
            victim.write_text(original, encoding="utf-8")
            expect(not check_tree(copy)[0], "restoring the mutated file did not clear the findings")
    if failures:
        print("com-boundary self-test FAILED:", *failures, sep="\n  ")
        return 1
    inert = sum(len(samples) for _, samples in RULES.values()) * len(_wrap_variants("x"))
    print(f"com-boundary self-test OK: {len(RULES)} rules, {proven} snippets flagged in code, {inert} comment/string/char "
          f"wrappings ignored, {mutated} mutations of real Core code caught")
    return 0


def main(argv) -> int:
    if argv[1:] == ["--self-test"]:
        return self_test()
    if len(argv) > 1:
        print(__doc__)
        return 2
    problems, stats = check_tree(ROOT)
    if problems:
        print("COM boundary violated:", *problems, sep="\n  ")
        return 1
    print(f"COM boundary verified: {stats['core']} Core files ({stats['core_lines']} code lines) free of COM "
          f"({stats['rules']} rules, dependency direction Core->COM-side absent), "
          f"{stats['com']} COM-side files still carry COM ({len(CANARIES)} canaries seen)")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
