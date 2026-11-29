# Security policy

## Reporting a vulnerability

Please report a vulnerability privately, not in a public issue:
[open a private report](../../security/advisories/new). Include the XL Edge version
(Settings > About XL Edge), your Excel version, what you observed, and the smallest
workbook or steps that show it, with private data removed.

A confirmed problem is fixed in a new release, and the advisory is published with it,
crediting you unless you ask otherwise. Only the latest release receives fixes.

## What XL Edge is, and what it can do

XL Edge is an Excel add-in (`.xlam`) written in VBA. It runs inside Excel with your
permissions and acts on the workbook you have open. In plain terms, it:

- **runs code when Excel loads it.** `Workbook_Open` switches on its events and registers
  its keyboard shortcuts. `Workbook_BeforeClose` removes the shortcuts again;
- **reaches the network only for two things.**
  - *Import from GitHub* downloads a Gist you name.
  - *The update check* (from 2.42, Main edition only): at most once a day, a few seconds
    after Excel starts, it reads one small file, `xledge-manifest.txt`, from this
    repository's latest release. You can turn it off in Settings. A Company edition never
    checks.
- **downloads an update only when you click Install now.** The download address is built by
  the add-in from this repository and the version number; the manifest cannot redirect it.
  The file must match the manifest's size and SHA-256 exactly or it is deleted. It is saved
  to Excel's own per-user add-ins folder and loaded with Excel's add-in mechanism. If its
  macros do not run, the update is undone. No other program or script is started.
- **writes files only where you choose**, plus its own update file in your add-ins folder.
  Exports go to the file you pick in the Save dialog. Update state (last check, skipped
  version) is kept in the per-user VBA settings area of the registry.
- **does not start other programs, call Windows APIs (`Declare`), delete files other than
  its own replaced add-in, send keystrokes, or download anything in the background.**
- **gives a worksheet nothing.** Excel lets any workbook's formulas call a loaded add-in's
  public functions. Every XL Edge function that reads its data, touches files or acts
  returns nothing when called from a cell (tested with formulas like `=CompanyList()` and
  `=SetConstant(...)`). Release builds contain no test hooks.

Settings are stored inside the add-in file itself, on a hidden sheet. An update carries them
over to the new version and checks they arrived intact before saving.

## How the code is checked

| Check | When | What fails it |
|---|---|---|
| **olevba / MacroRaptor** (oletools 0.60.2): the indicators a malware analyst or antivirus heuristic looks for in Office macros | every push and pull request, daily, every release | any indicator not listed in `security/accepted-findings.json` with a reason, a named reviewer and an expiry |
| **ClamAV** (official signatures, refreshed every run) and **YARA-X** with the full **YARA Forge** rule set (pinned release and SHA-256) | every push, daily, and on each release's files | any match not accepted in the policy; a scanner that misses its built-in positive control |
| **Semgrep** (`p/security-audit`, `p/secrets`, `p/python`) on the build and check scripts | every push and pull request, daily | any finding (inline `nosemgrep` is disabled) |
| **pip-audit** over the hash-locked tool requirements | every push and pull request, daily | any known advisory |
| **zizmor** on the GitHub Actions workflows | every push and pull request, daily | any finding |
| **Leak guard**: no private-edition material in this repository | every commit (pre-commit hook) and in CI | any private term |
| **Build checks**: the add-in compiles, every ribbon button has its macro, the test suites in `tools/tests` (see [CONTRIBUTING.md](CONTRIBUTING.md)), and 146 further functional checks kept with the maintainer's working files | every release build, on a PC with Excel | any failure |
| **Deep review** with Cloudflare's [security-audit](https://github.com/cloudflare/security-audit-skill) method | before minor and major releases | a confirmed finding blocks the release until fixed |

Every GitHub Action is pinned to a full commit SHA, scanner images to digests, and Python
tools to hash-locked requirement files. Dependabot proposes updates after a 7-day cooldown.

### Accepted findings

Some code in any real Excel add-in looks like what malware does. For example, code runs when
the add-in loads, and objects are created by name. Each such finding is listed in
[`security/accepted-findings.json`](security/accepted-findings.json) with:
- a reason, checked against the code;
- the reviewer who signed it off;
- an expiry date;
- the SHA-256 of the file it applies to.

A changed file needs a fresh review. An unexplained, expired, stale or unsigned entry
fails the check.

MacroRaptor rates XL Edge **SUSPICIOUS (A, W, X)**. That means its code can run on load
(A), can write files (W, only when you export) and creates objects by name (X,
`CreateObject`). Most of the X flag comes from the plain words "run" and "call" inside
messages. The policy explains each flag.

## Releases

1. `tools/release.py` refuses to release:
   - without release notes (`releases/v<version>.md`);
   - unless the build checks and scan policy pass;
   - if the add-in carries anything other than the shipping default settings.
2. It creates a **draft** release.
3. The Malware scan workflow scans the draft's own files and attaches
   `malware-report.md`, listing every file's SHA-256.
4. The release is published only after both scans pass.

To check a download, compare its SHA-256 with the one in the release's
`malware-report.md` and `xledge-manifest.txt`:

```powershell
Get-FileHash ".\XL Edge.xlam" -Algorithm SHA256
```

## What these checks do not prove

- They show what was scanned and found. They do not certify that XL Edge is free of bugs
  or safe for every use.
- The `.xlam` is built on a Windows PC with Excel, because Excel cannot run on GitHub's
  build machines. So there is **no build provenance** (no proof that CI built it).
- XL Edge is **not code-signed yet**, so Excel names no publisher, and files downloaded
  from the internet may need **Unblock** in File Properties before Excel runs the macros.
  Until signing is added, integrity rests on this repository's account security (2FA,
  protected tags, immutable releases) and on the published hashes.

## Reviews

**2026-11-28: focused review of the 2.42 updater and settings transfer**, following
Cloudflare's security-audit method, done by a reviewer that did not write the code.

| Result | Count | Notes |
|---|---|---|
| Confirmed, fixed before release | 6 | Includes the most serious: a macro-free workbook could call the add-in's public functions (test hooks, settings readers) from a cell formula. The other five tightened the loopback-only test check, the old-file clean-up, version handling during takeover, and the malware-scan workflow's token |
| Needing validation, resolved by a fix | 4 | Settings import opened with macros forced off and only `.xlsx` accepted; updates install only into Excel's per-user add-ins folder; release file naming |
| Open | 1 | Release authenticity rests on this repository's account security, because the manifest's hash is published with the file it describes. This closes when releases are code-signed (see "What these checks do not prove") |

Each fix has a test: `tools/tests/test_release_hardening.py`, `test_update.py`,
`test_takeover.py`. Details of unfixed findings are never published.
