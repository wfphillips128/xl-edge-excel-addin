r"""
Release XL Edge: every gate in order, refusing on the first failure.

    python tools\release.py --edition main               prepare dist\main\ (nothing leaves the PC)
    python tools\release.py --edition company            prepare dist\company\ for hand-out
    python tools\release.py --edition main --create-draft   ...then create a DRAFT GitHub release
                                                            (only after the user has said yes)

Gates (the release stops at the first one that fails):
  1. version: XLEDGE_VERSION in src\modules\modAbout.bas, and release notes for it
     (releases\v<ver>.md; Company may add ..\company-edition\releases\v<ver>.md)
  2. leak guard: nothing private in the public repo            (Main)
  3. build: tools\build.py for the edition (compile, modules, ribbon, icons)
  4. functional checks: checks\run_all.py against the built add-in (146 checks)
  5. scan policy: tools\security_scan.py (olevba + MacroRaptor, every finding signed)
  6. shipping data: the built add-in's tables equal the shipping defaults in data\
Then it writes dist\<edition>\xledge-manifest.txt (edition, version, file, size,
SHA-256) and RELEASE-NOTES.md (Company: generated install steps, then the notes
without their <!-- main-only --> blocks). With --create-draft (Main only), it creates a draft
release on GitHub with the .xlam, the manifest, the notes and the scan report; the
Malware scan workflow then scans the draft and attaches its report.
"""
import argparse, datetime, hashlib, json, os, re, shutil, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
PROJECT = os.path.dirname(REPO)
COMPANY = os.path.join(PROJECT, "company-edition")
CHECKS = os.path.join(PROJECT, "checks")           # the existing functional checks
STEMS = {"main": "XL Edge", "company": None}


def gate(n, label):
    print(f"\n[{n}] {label}", flush=True)


def stop(msg):
    print(f"\nRELEASE REFUSED: {msg}")
    sys.exit(1)


def run(args, env=None, cwd=None):
    return subprocess.run([sys.executable, *args], env=env, cwd=cwd).returncode


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 16), b""):
            h.update(block)
    return h.hexdigest()


def version():
    text = open(os.path.join(REPO, "src", "modules", "modAbout.bas"), encoding="utf-8").read()
    m = re.search(r'XLEDGE_VERSION\s+As\s+String\s*=\s*"([^"]+)"', text)
    if not m:
        stop("XLEDGE_VERSION not found in modAbout.bas")
    return m.group(1)


MAIN_ONLY = re.compile(r"[ \t]*<!-- main-only -->.*?<!-- /main-only -->[ \t]*\n?", re.S)


def strip_main_only(markdown):
    """Drop the <!-- main-only --> ... <!-- /main-only --> blocks of the release notes:
    text about the public download and self-updating, which is wrong for Company."""
    text = MAIN_ONLY.sub("", markdown.replace("\r\n", "\n"))
    if "main-only" in text:
        stop("release notes: a <!-- main-only --> marker has no partner")
    return re.sub(r"\n{3,}", "\n\n", text).rstrip() + "\n"


def unmark_main_only(markdown):
    """Main's RELEASE-NOTES.md: keep the main-only text, drop only the markers. The
    update dialog of every older copy shows this file as plain text, so the markers
    must never reach the published file."""
    text = re.sub(r"[ \t]*<!-- /?main-only -->[ \t]*\n?", "", markdown.replace("\r\n", "\n"))
    return re.sub(r"\n{3,}", "\n\n", text).rstrip() + "\n"


def company_notes(ver, stem, asset, size, digest, markdown):
    """RELEASE-NOTES.md for the Company edition: how to install it by hand (it never
    updates itself), then the release notes without the Main-only blocks."""
    target = f"{stem} {ver}.xlam"
    name = os.path.basename(asset)
    return f"""# XL Edge (Company edition) {ver}: how to install

| | |
|---|---|
| File | `{name}` |
| Size | {size:,} bytes |
| SHA-256 | `{digest}` |

This edition comes from your administrator and does not update itself. Installing takes
about two minutes. Your settings, company list and LAMBDA library come across from your
current version automatically. Save your work first; Excel can stay open.

1. **Rename** the file to `{target}`. Keep the version number in the name: Excel cannot
   open two add-ins with the same file name, and both are open for a moment while your
   settings are copied.
2. **Save** it in Excel's add-ins folder. Paste `%APPDATA%\\Microsoft\\AddIns` into File
   Explorer's address bar to open it.
3. **Unblock** it: right-click the file > **Properties** > tick **Unblock** > OK. (No Unblock
   box? Skip this step.) Without it, Windows may stop the add-in's macros from running.
4. In Excel: **File > Options > Add-ins > Manage: Excel Add-ins > Go... > Browse...**, pick
   `{target}` > OK. XL Edge {ver} finds your old version, copies your settings into itself,
   checks they arrived intact and turns the old version off. No restart is needed.

Optional: check you have the genuine file. In PowerShell, run
`Get-FileHash "$env:APPDATA\\Microsoft\\AddIns\\{target}" -Algorithm SHA256`
and compare the result with the SHA-256 above.

**Check it worked:** **Settings > Updates & Support > What's New** shows the {ver} notes. An unticked older XL Edge entry left in the
Add-ins list is harmless: click it and let Excel remove it.

---

""" + strip_main_only(markdown)


def write_whats_new(markdown):
    """Regenerate WhatsNewText() in src\\modules\\modWhatsNew.bas from the release
    notes, so the add-in's What's New and the GitHub release say the same words.
    Main-only blocks are left out: the dialog is shared by both editions and is
    read after installing, so download and upgrade steps do not belong in it.
    Returns True when the file changed."""
    lines, headings = [], set()
    for raw in strip_main_only(markdown).split("\n"):
        t = raw.rstrip()
        if t.startswith("#"):
            headings.add(len(lines))
        t = re.sub(r"^#+\s*", "", t)                        # headings -> plain lines
        t = re.sub(r"\*\*(.+?)\*\*", r"\1", t)              # bold
        t = t.replace("`", "")
        t = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", t)      # [text](link) -> text
        t = re.sub(r"^(\s*)- ", r"\1* ", t)
        lines.append(t)
    # Re-join lines the .md file wraps at 90 characters: the dialog's text box
    # wraps by itself, and hard breaks inside a sentence look ragged there.
    joined, prev_heading = [], False
    for k, t in enumerate(lines):
        starts_item = bool(re.match(r"^\s*(\* |\d+\. )", t))
        if joined and t.strip() and joined[-1].strip() and not prev_heading and not starts_item \
                and k not in headings:
            joined[-1] = joined[-1].rstrip() + " " + t.strip()
        else:
            joined.append(t)
            prev_heading = k in headings
    lines = joined
    while lines and not lines[-1]:
        lines.pop()
    body = ['Public Function WhatsNewText() As String', '    Dim s As String']
    for t in lines:
        for k in range(0, max(len(t), 1), 180):              # VBA lines stay well under 1,023 characters
            part = t[k:k + 180].replace('"', '""')
            last = k + 180 >= len(t)
            body.append(f'    s = s & "{part}"' + (' & vbCrLf' if last else ''))
    body += ['    WhatsNewText = s', 'End Function']
    path = os.path.join(REPO, "src", "modules", "modWhatsNew.bas")
    text = open(path, encoding="utf-8", newline="").read()
    nl = "\r\n" if "\r\n" in text else "\n"
    start = text.index("' BEGIN GENERATED (tools\\release.py)")
    end = text.index("' END GENERATED")
    new = text[:start] + "' BEGIN GENERATED (tools\\release.py)" + nl + nl.join(body) + nl + text[end:]
    if new == text:
        return False
    new.encode("cp1252")                                     # fail here, not in the build, on a bad character
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(new)
    return True


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--edition", choices=["main", "company"], required=True)
    ap.add_argument("--create-draft", action="store_true", help="Main only: create the draft GitHub release")
    ap.add_argument("--skip-checks", action="store_true", help="skip gate 4 (for a dry run only; never for a real release)")
    a = ap.parse_args()
    ed = a.edition
    if a.create_draft and ed != "main":
        stop("only the Main edition is published to GitHub; Company is handed out manually")
    stem = STEMS[ed] or json.load(open(os.path.join(COMPANY, "edition.json"), encoding="utf-8"))["file_stem"]
    out = os.path.join(PROJECT, "dist", ed)
    xlam = os.path.join(out, stem + ".xlam")

    ver = version()
    gate(1, f"version {ver} has release notes")
    notes = os.path.join(REPO, "releases", f"v{ver}.md")
    if not os.path.exists(notes):
        stop(f"no release notes: write releases\\v{ver}.md first")
    extra_notes = os.path.join(COMPANY, "releases", f"v{ver}.md") if ed == "company" else None
    if not open(notes, encoding="utf-8").readline().startswith(f"# XL Edge {ver}:"):
        stop(f"releases\\v{ver}.md must start with '# XL Edge {ver}:'. What's New shows that line, so a "
             "different number there would contradict the version in the window's title")
    print("  ok:", notes)
    if write_whats_new(open(notes, encoding="utf-8").read()):
        print("  modWhatsNew.bas regenerated from the release notes - commit it with the release")

    if ed == "main":
        gate(2, "leak guard")
        if run([os.path.join(REPO, "checks", "leak_guard.py")]):
            stop("the leak guard found private material in the public repo")

    gate(3, "build")
    if run([os.path.join(HERE, "build.py"), "--edition", ed]):
        stop("the build failed its checks")

    if a.skip_checks:
        print("\n[4] functional checks SKIPPED (--skip-checks): this is a dry run, not a release")
    else:
        gate(4, "functional checks (checks\\run_all.py) on the built add-in")
        env = dict(os.environ, XLEDGE_XLAM=xlam, XLEDGE_BUILT="1")   # test the build as built
        if run([os.path.join(CHECKS, "run_all.py")], env=env, cwd=CHECKS):
            stop("functional checks failed - see checks\\out\\*.log")

    gate(5, "security scan policy")
    if run([os.path.join(HERE, "security_scan.py"), "--edition", ed]):
        stop(f"the scan policy failed - see dist\\{ed}\\security-scan.md "
             "(new findings need a reason; PENDING entries need your sign-off)")

    gate(6, "the built add-in carries the shipping data only")
    sys.path.insert(0, HERE)
    import data_check                                   # in-process: no subprocess with outside input
    if data_check.main(xlam, ed):
        stop("the built add-in's tables differ from the shipping defaults in data\\")

    # ---- package
    # The release file has no spaces in its name: GitHub renames an uploaded
    # "XL Edge.xlam" to "XL.Edge.xlam", and the updater only accepts names made
    # of letters, digits, dot, dash and underscore.
    asset = os.path.join(out, f"XL-Edge-{ver}.xlam" if ed == "main" else f"XL-Edge-{ed.title()}-{ver}.xlam")
    shutil.copyfile(xlam, asset)
    size, digest = os.path.getsize(asset), sha256(asset)
    manifest = os.path.join(out, "xledge-manifest.txt")
    with open(manifest, "w", encoding="utf-8", newline="\n") as f:
        f.write(f"edition={'Main' if ed == 'main' else 'Company'}\nversion={ver}\nfile={os.path.basename(asset)}\n"
                f"size={size}\nsha256={digest}\nbuilt={datetime.date.today().isoformat()}\n")
    rn = os.path.join(out, "RELEASE-NOTES.md")
    md = open(notes, encoding="utf-8").read()
    strip_main_only(md)                 # refuses an unpaired marker for either edition
    with open(rn, "w", encoding="utf-8", newline="\n") as f:
        f.write(unmark_main_only(md) if ed == "main" else company_notes(ver, stem, asset, size, digest, md))
    if extra_notes and os.path.exists(extra_notes):
        with open(rn, "a", encoding="utf-8") as f:
            f.write("\n\n" + open(extra_notes, encoding="utf-8").read())
    print(f"\nREADY: {asset}\n  size {size:,} bytes  sha256 {digest}\n  {manifest}\n  {rn}")

    if a.create_draft:
        tag = f"v{ver}"
        # RELEASE-NOTES.md is read by the update dialog; the manifest by the update check.
        files = [asset, manifest, rn, os.path.join(out, "security-scan.md")]
        r = subprocess.run(["gh", "release", "create", tag, "--draft", "--title", f"XL Edge {ver}",
                            "--notes-file", rn, *files], cwd=REPO)
        if r.returncode:
            stop("gh release create failed")
        print(f"\nDraft release {tag} created. Next: run the Malware scan workflow with release-tag={tag}; "
              f"publish the draft only when it and Security are green.")
    elif ed == "main":
        print("\nNothing was published. Re-run with --create-draft (after saying yes) to create the draft release.")
    else:
        print("\nCompany edition: hand out the .xlam and RELEASE-NOTES.md from dist\\company\\ yourself.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
