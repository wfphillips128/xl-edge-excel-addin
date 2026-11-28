r"""
VBA / Office adapter: run olevba and MacroRaptor (oletools) and write findings
for check_policy.py.

    python olevba_scan.py <root> <findings.json> [file or folder ...]

Scans each .bas/.cls/.frm source file and each Office file (.xlsm/.xlam/.docm/...)
given (default: everything under <root>). olevba reports what a malware analyst
or an antivirus heuristic would see:
  AutoExec    code that runs by itself (Workbook_Open, Auto_Open, control events)
  Suspicious  keywords such as Shell, CreateObject, ADODB.Stream, Kill, Environ
  IOC         URLs, IP addresses, executable file names inside the code
For built Office files, MacroRaptor adds its one-line verdict: SUSPICIOUS when
the code can run by itself (A) AND write files (W) or execute something (X).

To keep the policy reviewable:
  - source files are scanned with their COMMENTS removed (olevba matches plain
    words like "open" or "run" in comments otherwise);
  - hex/base64-looking text (formulas, GUIDs) is not reported;
  - one finding per rule per file, not per occurrence.
Each finding: {"scanner", "rule": "<type>:<keyword>", "path", "sha256", "detail"}.
"""
import hashlib, json, os, re, subprocess, sys, tempfile

SOURCE_EXT = (".bas", ".cls", ".frm")
OFFICE_EXT = (".xlsm", ".xlam", ".xlsb", ".xls", ".docm", ".dotm", ".pptm", ".ppam")
NOISE_TYPES = {"Hex String", "Base64 String", "Dridex String", "VBA string"}
NOISE_KEYWORDS = {"Base64 Strings", "Hex Strings"}


def sha256(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


def strip_comments(text):
    """Remove VBA comments (' ... and Rem ...) outside string literals; keep the line count."""
    out = []
    for line in text.splitlines():
        in_str, cut = False, None
        for i, ch in enumerate(line):
            if ch == '"':
                in_str = not in_str
            elif ch == "'" and not in_str:
                cut = i
                break
        code = line[:cut] if cut is not None else line
        if re.match(r"^\s*Rem(\s|$)", code, re.I):
            code = ""
        out.append(code)
    return "\n".join(out)


def olevba_json(path):
    out = subprocess.run([sys.executable, "-m", "oletools.olevba", "-j", "--decode", path],
                         capture_output=True, text=True, encoding="utf-8", errors="replace")
    try:
        data = json.loads(out.stdout, strict=False)   # code text can hold raw control characters
    except json.JSONDecodeError:
        sys.exit(f"olevba gave no JSON for {path}:\n{out.stderr[-800:]}")
    return [d for d in data if isinstance(d, dict) and d.get("type") != "MetaInformation"]


def mraptor_verdict(path):
    out = subprocess.run([sys.executable, "-m", "oletools.mraptor", path], capture_output=True, text=True,
                         encoding="utf-8", errors="replace").stdout
    m = re.search(r"^(SUSPICIOUS|Macro OK|No Macro|ERROR)\s*\|\s*([AWX]*)\s*\|", out, re.M)
    return (m.group(1), m.group(2)) if m else ("ERROR", "unparsed")


def code_digest(path):
    """Hash of the VBA code inside an Office file (module name + code, sorted).

    A rebuilt workbook has new bytes every time (timestamps), so its file hash
    would make every build look like a new finding. The code hash changes only
    when the code does."""
    data = json.loads(subprocess.run([sys.executable, "-m", "oletools.olevba", "-j", "--decode", path],
                                     capture_output=True, text=True, encoding="utf-8", errors="replace").stdout, strict=False)
    parts = []
    for d in data:
        for m in (d.get("macros") or []) if isinstance(d, dict) else []:
            parts.append(m.get("vba_filename", "") + "\n" + (m.get("code") or "").replace("\r\n", "\n"))
    return "code:" + hashlib.sha256("\n".join(sorted(parts)).encode("utf-8")).hexdigest()


def scan_file(root, path):
    rel = os.path.relpath(path, root).replace("\\", "/")
    digest, found, target, tmp = sha256(path), [], path, None
    if path.lower().endswith(SOURCE_EXT):
        tmp = tempfile.NamedTemporaryFile("w", suffix=os.path.splitext(path)[1], delete=False,
                                          encoding="cp1252", errors="replace")
        tmp.write(strip_comments(open(path, encoding="utf-8", errors="replace").read()))
        tmp.close()
        target = tmp.name
    try:
        entries = olevba_json(target)
    finally:
        if tmp:
            os.unlink(tmp.name)
    if path.lower().endswith(OFFICE_EXT):
        # A built file is judged as a whole (MacroRaptor's verdict, and olevba's
        # whole-file indicators such as VBA stomping); its code was already
        # reviewed line by line as source, so per-keyword findings are skipped.
        # Named by file name only, so the same built file gives the same entry
        # whether it is scanned in dist/ on the PC or as a release file in CI.
        rel = "built/" + os.path.basename(path)
        digest = code_digest(path)
        verdict, flags = mraptor_verdict(path)
        if verdict != "No Macro":
            found.append({"scanner": "mraptor", "rule": f"{verdict}:{flags or '-'}", "path": rel,
                          "sha256": digest, "detail": "MacroRaptor: A=runs by itself, W=writes files, X=executes"})
        for entry in entries:
            for a in entry.get("analysis") or []:
                if a.get("keyword") in ("VBA Stomping",):
                    found.append({"scanner": "olevba", "rule": f"{a.get('type')}:{a.get('keyword')}", "path": rel,
                                  "sha256": digest, "detail": a.get("description", "")})
        uniq = {(f["scanner"], f["rule"], f["path"]): f for f in found}
        return list(uniq.values())
    for entry in entries:
        for a in entry.get("analysis") or []:
            if a.get("type") in NOISE_TYPES or a.get("keyword") in NOISE_KEYWORDS:
                continue
            found.append({"scanner": "olevba", "rule": f"{a.get('type')}:{a.get('keyword')}",
                          "path": rel, "sha256": digest, "detail": a.get("description", "")})
    uniq = {(f["scanner"], f["rule"], f["path"]): f for f in found}
    return list(uniq.values())


def main():
    root, out = os.path.abspath(sys.argv[1]), sys.argv[2]
    targets = [os.path.abspath(p) for p in sys.argv[3:]] or [root]
    files = []
    for t in targets:
        if os.path.isfile(t):
            files.append(t)
        else:
            for r, dirs, names in os.walk(t):
                dirs[:] = [d for d in dirs if d not in (".git", "__pycache__", "node_modules")]
                files += [os.path.join(r, n) for n in names if n.lower().endswith(SOURCE_EXT + OFFICE_EXT)]
    findings = []
    for f in sorted(files):
        findings += scan_file(root, f)
    with open(out, "w", encoding="utf-8") as fh:
        json.dump(findings, fh, indent=1)
    print(f"olevba: {len(files)} files, {len(findings)} findings -> {out}")


if __name__ == "__main__":
    main()
