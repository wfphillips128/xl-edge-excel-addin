r"""
Judge scanner findings against an accepted-findings policy. No dependencies.

    python check_policy.py <findings.json> <policy.json> [--report out.md] [--today YYYY-MM-DD]

findings.json  a list the scanners wrote, one entry per finding:
    {"scanner": "olevba", "rule": "AutoExec:Workbook_Open", "path": "src/objects/ThisWorkbook.cls",
     "sha256": "<file hash>", "detail": "free text"}
policy.json    {"accepted": [ {"scanner", "rule", "path", "sha256", "reason", "reviewer", "expires"} ]}

The check FAILS when any of these is true (the rules xlide's malware policy uses):
  - a finding has no matching policy entry (new, unexplained finding)
  - an entry matches but has expired, or has no reason / reviewer / expiry
  - an entry uses a wildcard ("*", "?") anywhere - every acceptance names one exact thing
  - an entry matches no current finding (stale - remove it so it cannot hide a future one)
  - an entry's reviewer starts with "PENDING" (drafted, not yet signed off by a person)
An entry matches a finding only when scanner, rule, path AND sha256 are all equal, so
changing an accepted file forces a fresh review.
"""
import argparse, datetime, io, json, sys

if not isinstance(sys.stdout, io.TextIOWrapper) or sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

KEY = ("scanner", "rule", "path", "sha256")
REQUIRED = KEY + ("reason", "reviewer", "expires")


def judge(findings, policy, today):
    problems, accepted_rows = [], []
    entries = policy.get("accepted", [])
    used = [False] * len(entries)
    for i, e in enumerate(entries):
        missing = [k for k in REQUIRED if not str(e.get(k, "")).strip()]
        if missing:
            problems.append(f"policy entry {i + 1} is missing {', '.join(missing)}")
        if str(e.get("reviewer", "")).upper().startswith("PENDING"):
            problems.append(f"policy entry {i + 1} ({e.get('rule')} in {e.get('path')}) is drafted but not "
                            f"reviewed - a person must read the reason and put their name in 'reviewer'")
        if any(ch in str(e.get(k, "")) for k in KEY for ch in "*?"):
            problems.append(f"policy entry {i + 1} uses a wildcard; name the exact item")
        try:
            if datetime.date.fromisoformat(str(e.get("expires"))) < today:
                problems.append(f"policy entry {i + 1} ({e.get('rule')} in {e.get('path')}) expired {e.get('expires')}")
        except ValueError:
            problems.append(f"policy entry {i + 1} has an expiry that is not a YYYY-MM-DD date")
    for f in findings:
        match = next((i for i, e in enumerate(entries) if all(str(e.get(k)) == str(f.get(k)) for k in KEY)), None)
        if match is None:
            problems.append(f"NEW finding: {f.get('scanner')} {f.get('rule')} in {f.get('path')}"
                            f"{(' - ' + f['detail']) if f.get('detail') else ''}")
        else:
            used[match] = True
            accepted_rows.append((f, entries[match]))
    for i, e in enumerate(entries):
        if not used[i]:
            problems.append(f"STALE policy entry {i + 1}: {e.get('scanner')} {e.get('rule')} in {e.get('path')} "
                            f"matches no current finding (file changed or finding gone) - review and remove it")
    return problems, accepted_rows


def write_report(path, findings, problems, accepted_rows, today):
    lines = [f"# Scan policy report ({today.isoformat()})", "",
             f"- Findings: {len(findings)}", f"- Accepted with a written reason: {len(accepted_rows)}",
             f"- Problems: {len(problems)}", f"- Result: **{'PASS' if not problems else 'FAIL'}**", ""]
    if problems:
        lines += ["## Problems", ""] + [f"- {p}" for p in problems] + [""]
    if accepted_rows:
        lines += ["## Accepted findings", "", "| Scanner | Rule | File | Reason | Reviewer | Expires |",
                  "|---|---|---|---|---|---|"]
        for f, e in accepted_rows:
            lines.append(f"| {f['scanner']} | {f['rule']} | `{f['path']}` | {e['reason']} | {e['reviewer']} | {e['expires']} |")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("findings")
    ap.add_argument("policy")
    ap.add_argument("--report")
    ap.add_argument("--today")
    ap.add_argument("--under", action="append", default=[],
                    help="judge only findings and entries whose path starts with this (repeatable); "
                         "e.g. CI, which has the source but not the built files, passes --under src/")
    a = ap.parse_args(argv)
    today = datetime.date.fromisoformat(a.today) if a.today else datetime.date.today()
    findings = json.load(open(a.findings, encoding="utf-8"))
    policy = json.load(open(a.policy, encoding="utf-8"))
    if a.under:
        def keep(x):
            return any(str(x.get("path", "")).startswith(u) for u in a.under)
        findings = [f for f in findings if keep(f)]
        policy = dict(policy, accepted=[e for e in policy.get("accepted", []) if keep(e)])
    problems, accepted = judge(findings, policy, today)
    if a.report:
        write_report(a.report, findings, problems, accepted, today)
    for p in problems:
        print("  FAIL:", p)
    print(f"policy check: {len(findings)} findings, {len(accepted)} accepted, {len(problems)} problem(s) -> "
          f"{'PASS' if not problems else 'FAIL'}")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
