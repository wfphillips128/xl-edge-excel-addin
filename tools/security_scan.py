r"""
Local security scan for one edition: olevba + MacroRaptor over the source and the
built add-in, judged against the accepted-findings policy.

    python tools\security_scan.py --edition main        (default)
    python tools\security_scan.py --edition company
    python tools\security_scan.py --edition main --draft   add NEW findings to the
                                                           policy as PENDING drafts

Main:     scans src\ and ..\dist\main\XL Edge.xlam,
          policy security\accepted-findings.json (public, in this repo).
Company:  scans the overlay's extra modules and ..\dist\company\<stem>.xlam,
          policy ..\company-edition\security\accepted-findings.json (private).
          The shared modules are covered by Main's policy, so they are not repeated.
Writes the report to ..\dist\<edition>\security-scan.md. Exit code 1 on any problem.
"""
import argparse, json, os, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
PROJECT = os.path.dirname(REPO)
SEC = os.path.join(REPO, "security")
COMPANY = os.path.join(PROJECT, "company-edition")


def run(*args):
    return subprocess.run([sys.executable, *args]).returncode


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--edition", choices=["main", "company"], default="main")
    ap.add_argument("--draft", action="store_true")
    a = ap.parse_args()
    out_dir = os.path.join(os.environ.get("XLEDGE_DIST") or os.path.join(PROJECT, "dist"), a.edition)
    os.makedirs(out_dir, exist_ok=True)
    findings = os.path.join(out_dir, "security-findings.json")
    if a.edition == "main":
        root, policy = REPO, os.path.join(SEC, "accepted-findings.json")
        targets = [os.path.join(REPO, "src"), os.path.join(out_dir, "XL Edge.xlam")]
    else:
        cfg = json.load(open(os.path.join(COMPANY, "edition.json"), encoding="utf-8"))
        root, policy = COMPANY, os.path.join(COMPANY, "security", "accepted-findings.json")
        os.makedirs(os.path.dirname(policy), exist_ok=True)
        targets = [os.path.join(COMPANY, "modules"), os.path.join(out_dir, cfg["file_stem"] + ".xlam")]
    for t in targets:
        if not os.path.exists(t):
            sys.exit(f"missing {t} - run tools\\build.py first")
    if run(os.path.join(SEC, "olevba_scan.py"), root, findings, *targets):
        return 1
    if a.draft:
        reasons = json.load(open(os.path.join(SEC, "reasons.json"), encoding="utf-8"))
        private = os.path.join(COMPANY, "security", "reasons.json")
        if a.edition == "company" and os.path.exists(private):
            reasons.update(json.load(open(private, encoding="utf-8")))     # edition-specific reasons win
        merged = os.path.join(out_dir, "reasons-merged.json")
        json.dump(reasons, open(merged, "w", encoding="utf-8"), indent=1)
        run(os.path.join(SEC, "draft_policy.py"), findings, policy, merged)
    if not os.path.exists(policy):
        json.dump({"accepted": []}, open(policy, "w", encoding="utf-8"))
    return run(os.path.join(SEC, "check_policy.py"), findings, policy,
               "--report", os.path.join(out_dir, "security-scan.md"))


if __name__ == "__main__":
    sys.exit(main())
