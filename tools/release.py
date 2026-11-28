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
  4. functional checks: checks\run_all.py against the built add-in (149 checks)
  5. scan policy: tools\security_scan.py (olevba + MacroRaptor, every finding signed)
  6. shipping data: the built add-in's tables equal the shipping defaults in data\
Then it writes dist\<edition>\xledge-manifest.txt (edition, version, file, size,
SHA-256) and RELEASE-NOTES.md. With --create-draft (Main only), it creates a draft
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
    print("  ok:", notes)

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
        env = dict(os.environ, XLEDGE_XLAM=xlam)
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
    size, digest = os.path.getsize(xlam), sha256(xlam)
    manifest = os.path.join(out, "xledge-manifest.txt")
    with open(manifest, "w", encoding="utf-8", newline="\n") as f:
        f.write(f"edition={'Main' if ed == 'main' else 'Company'}\nversion={ver}\nfile={os.path.basename(xlam)}\n"
                f"size={size}\nsha256={digest}\nbuilt={datetime.date.today().isoformat()}\n")
    rn = os.path.join(out, "RELEASE-NOTES.md")
    shutil.copyfile(notes, rn)
    if extra_notes and os.path.exists(extra_notes):
        with open(rn, "a", encoding="utf-8") as f:
            f.write("\n\n" + open(extra_notes, encoding="utf-8").read())
    print(f"\nREADY: {xlam}\n  size {size:,} bytes  sha256 {digest}\n  {manifest}\n  {rn}")

    if a.create_draft:
        tag = f"v{ver}"
        files = [xlam, manifest, os.path.join(out, "security-scan.md")]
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
