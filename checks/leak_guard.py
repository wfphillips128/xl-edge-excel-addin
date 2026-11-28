r"""
Leak guard: fail if anything private to the Company edition is in this
(public) repository.

    python checks\leak_guard.py            scan the working tree
    python checks\leak_guard.py --staged   scan only what is staged (pre-commit hook)

The words to look for are worked out from the private overlay folder
(..\company-edition), so this public file never has to name them:
  - the overlay's module names and every procedure name inside them
  - every id / onAction in the overlay's ribbon groups, and its group labels
  - every value in the overlay's own data tables (e.g. the company list)
  - any extra line in ..\company-edition\leak-terms.txt
When the overlay folder is absent (for example on GitHub's CI runners) there is
nothing private to compare against, and the check says so and passes.
"""
import io, json, os, re, subprocess, sys

if not isinstance(sys.stdout, io.TextIOWrapper) or sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OVERLAY = os.path.join(os.path.dirname(REPO), "company-edition")
MIN_LEN = 6                       # shorter words are too common to mean anything
TEXT_EXT = (".bas", ".cls", ".frm", ".xml", ".rels", ".json", ".md", ".txt", ".py", ".yml",
            ".yaml", ".ps1", ".csv", ".gitignore", ".gitattributes", ".toml", ".cfg", ".ini")
PACKAGE_EXT = (".xlsm", ".xlam", ".xlsb", ".zip")   # built add-ins / archives: refused outright
SCAN_INSIDE = (".xlsx", ".docx", ".pptx")           # documents (e.g. docs/guides): their XML is scanned


def private_terms():
    terms = set()
    mods = os.path.join(OVERLAY, "modules")
    for n in os.listdir(mods):
        terms.add(os.path.splitext(n)[0])
        code = open(os.path.join(mods, n), encoding="utf-8", errors="replace").read()
        terms.update(re.findall(r"^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Sub|Function|Property\s+\w+)\s+(\w+)",
                                code, re.M | re.I))
    frag = open(os.path.join(OVERLAY, "ribbon-groups.xml"), encoding="utf-8").read()
    terms.update(re.findall(r'\b(?:id|onAction)="([^"]+)"', frag))
    terms.update(re.findall(r'<group [^>]*label="([^"]+)"', frag))
    tables = os.path.join(OVERLAY, "data", "tables")
    if os.path.isdir(tables):
        for n in os.listdir(tables):
            t = json.load(open(os.path.join(tables, n), encoding="utf-8"))
            terms.update(str(v) for row in t.get("values", []) for v in row if isinstance(v, str))
    extra = os.path.join(OVERLAY, "leak-terms.txt")
    if os.path.exists(extra):
        terms.update(ln.strip() for ln in open(extra, encoding="utf-8") if ln.strip() and not ln.startswith("#"))
    return sorted(t for t in terms if len(t) >= MIN_LEN)


def files_to_scan(staged):
    if staged:
        out = subprocess.run(["git", "-C", REPO, "diff", "--cached", "--name-only", "--diff-filter=ACMR"],
                             capture_output=True, text=True, check=True).stdout
        return [os.path.join(REPO, p) for p in out.split("\n") if p]
    found = []
    for root, dirs, files in os.walk(REPO):
        dirs[:] = [d for d in dirs if d not in (".git", "__pycache__")]
        found += [os.path.join(root, f) for f in files]
    return found


def read_text(path):
    low = path.lower()
    if low.endswith(PACKAGE_EXT):
        return "LEAK-GUARD: a built workbook or archive does not belong in the source repo"
    if low.endswith(SCAN_INSIDE):
        import zipfile
        with zipfile.ZipFile(path) as z:            # cell text, sheet names, comments, properties
            return "\n".join(z.read(n).decode("utf-8", "replace") for n in z.namelist()
                             if n.endswith((".xml", ".rels")))
    if low.endswith(TEXT_EXT) or "." not in os.path.basename(path):
        return open(path, encoding="utf-8", errors="replace").read()
    return None                                    # images and .frx binaries


def main():
    staged = "--staged" in sys.argv
    if not os.path.isdir(OVERLAY):
        print("leak guard: no private overlay on this machine - nothing private to compare against. PASS")
        return 0
    terms = private_terms()
    pattern = re.compile("|".join(re.escape(t) for t in sorted(terms, key=len, reverse=True)), re.I)
    hits = []
    for path in files_to_scan(staged):
        rel = os.path.relpath(path, REPO)
        if pattern.search(os.path.basename(path)):
            hits.append((rel, 0, "file name"))
        text = read_text(path)
        if text is None:
            continue
        if text.startswith("LEAK-GUARD:"):
            hits.append((rel, 0, text[12:]))
            continue
        for i, line in enumerate(text.splitlines(), 1):
            m = pattern.search(line)
            if m:
                hits.append((rel, i, m.group(0)))
    if hits:
        print(f"leak guard: FAIL - {len(hits)} private item(s) found in the public repo:")
        for rel, line, what in hits[:50]:
            print(f"   {rel}:{line}  {what}")
        return 1
    print(f"leak guard: PASS - {len(terms)} private terms checked, none found in the public repo")
    return 0


if __name__ == "__main__":
    sys.exit(main())
