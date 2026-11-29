r"""
Draft accepted-findings entries for review. It never approves anything itself.

    python draft_policy.py <findings.json> <policy.json> <reasons.json> [--months 12]

- Keeps every existing entry that still matches a current finding.
- Drops stale entries (prints them, so the removal is visible in the diff).
- Adds an entry for each NEW finding, with the reason taken from reasons.json and
  reviewer "PENDING". check_policy.py fails until a person reads each reason and
  replaces PENDING with their name. That review is the point of the policy.

reasons.json maps "rule@file" (one file), a rule, or a rule prefix ending in ":" or "/", to the reason, e.g.
  {"AutoExec:Workbook_Open": "Sets up the ribbon and shortcuts when the add-in loads.",
   "IOC:": "A documentation link or the add-in's own download source."}
A finding with no matching reason gets "TODO: explain why this is needed".
"""
import argparse, datetime, json, sys

KEY = ("scanner", "rule", "path", "sha256")


def reason_for(rule, reasons, path=""):
    # Most specific first: "rule@file" (a reason for one file), then the rule, then a prefix.
    specific = f"{rule}@{path.split('/')[-1]}"
    if specific in reasons:
        return reasons[specific]
    if rule in reasons:
        return reasons[rule]
    prefixes = sorted((k for k in reasons if k.endswith((":", "/")) and rule.startswith(k)), key=len, reverse=True)
    return reasons[prefixes[0]] if prefixes else "TODO: explain why this is needed"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("findings")
    ap.add_argument("policy")
    ap.add_argument("reasons")
    ap.add_argument("--months", type=int, default=12)
    a = ap.parse_args()
    findings = json.load(open(a.findings, encoding="utf-8"))
    try:
        policy = json.load(open(a.policy, encoding="utf-8"))
    except FileNotFoundError:
        policy = {"accepted": []}
    reasons = json.load(open(a.reasons, encoding="utf-8"))
    expires = (datetime.date.today() + datetime.timedelta(days=30 * a.months)).isoformat()

    current = {tuple(str(f[k]) for k in KEY): f for f in findings}
    kept, dropped = [], []
    for e in policy.get("accepted", []):
        (kept if tuple(str(e.get(k)) for k in KEY) in current else dropped).append(e)
    have = {tuple(str(e.get(k)) for k in KEY) for e in kept}
    added = []
    for key, f in sorted(current.items()):
        if key not in have:
            added.append({"scanner": f["scanner"], "rule": f["rule"], "path": f["path"], "sha256": f["sha256"],
                          "reason": reason_for(f["rule"], reasons, f["path"]), "reviewer": "PENDING", "expires": expires})
    policy["accepted"] = sorted(kept + added, key=lambda e: (e["path"], e["scanner"], e["rule"]))
    with open(a.policy, "w", encoding="utf-8") as fh:
        json.dump(policy, fh, indent=1, ensure_ascii=False)
        fh.write("\n")
    for e in dropped:
        print(f"  removed stale: {e['scanner']} {e['rule']} in {e['path']}")
    todo = sum(1 for e in added if e["reason"].startswith("TODO"))
    print(f"draft policy: kept {len(kept)}, removed {len(dropped)}, added {len(added)} for review "
          f"({todo} still need a reason) -> {a.policy}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
