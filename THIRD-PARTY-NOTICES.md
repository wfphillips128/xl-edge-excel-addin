# Third-party notices

XL Edge's own code is MIT licensed (see [LICENSE](LICENSE)). Its build, security and
release process draws on the projects below. No code from them is included in the
add-in itself.

## xlide_vbide

https://github.com/WilliamSmithEdward/xlide_vbide. MIT License, Copyright (c) 2026
William Smith Edward.

The model for the release gates (Security / Malware scan / publish only when both pass),
the accepted-findings policy (an exact match on scanner, rule, path and SHA-256, with a
written reason, a reviewer and an expiry), the pinning practice, the GitHub Actions and
scanner-image pins in `.github/`, `scorecard.yml`, and the design of XL Edge's update
check.

## security-audit (Cloudflare)

https://github.com/cloudflare/security-audit-skill. MIT License, Copyright (c)
Cloudflare, Inc.

The method used for XL Edge's deep security reviews, and its supply-chain guidance on
update integrity.

## Scanners run by the workflows (not distributed)

oletools (olevba, MacroRaptor), BSD-2-Clause, Philippe Lagadec · ClamAV, GPL-2.0, Cisco
Talos · YARA-X, BSD-3-Clause, VirusTotal · YARA Forge rule set, with per-rule licences
(see the YARA Forge release) · Semgrep Community Edition, LGPL-2.1 · pip-audit,
Apache-2.0 · zizmor, MIT.
