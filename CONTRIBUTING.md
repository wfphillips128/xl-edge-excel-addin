# Contributing to XL Edge

Thank you for helping. XL Edge is maintained by one person, so the process is kept simple.

## Reporting a bug or asking for a feature

Open an [issue](../../issues). Please include:
- the XL Edge version (**Settings > About XL Edge**) and your Excel version;
- what you did, what you expected, and what happened;
- the smallest workbook or steps that show it, with private data removed.

Issues are searchable and stay public, so they are also the place to discuss ideas.

**Security problems are different:** please do not open a public issue. Follow
[SECURITY.md](SECURITY.md) to report privately.

## Proposing a change

1. Open an issue first and describe the change, so we can agree on it before you spend time.
2. Then send a pull request against `main`. Every pull request runs the Security and
   Malware scan workflows; they must pass.
3. The maintainer builds and tests the add-in on a Windows PC with Excel (Excel cannot run on
   GitHub's machines), and releases it.

### What an acceptable change looks like

- **Edit the source in `src/`, never a built workbook.** `src/modules`, `src/forms`,
  `src/objects` and `src/ribbon` are the add-in's source, stored as UTF-8 text.
  `tools/build.py` builds the `.xlam` from them.
- **VBA style:** `Option Explicit` in every module, and the project must compile
  (**Debug > Compile** in the VBA editor; `tools/build.py` checks it). Match the style of the
  surrounding code, and explain *why* in comments where it is not obvious.
- **Keep the add-in's safety rules** (see SECURITY.md): no `Declare` (Windows API calls), no
  starting other programs, no downloads in the background, and any `Public Function` that
  reads XL Edge's data, touches files or acts must begin with
  `If modXLEdgeHelpers.FromCell() Then Exit Function`.
- **Every new scanner finding needs a reason.** If your change adds something olevba flags,
  explain it in the pull request; the maintainer reviews it and signs it into
  `security/accepted-findings.json`.
- **Nothing private.** The leak guard (`checks/leak_guard.py`, also a pre-commit hook) must
  pass.

## Tests

**Policy: major new functionality comes with an automated test**, and a bug fix comes with a
test that would have caught it where that is practical. Tests are Python scripts that drive a
throwaway copy of Excel over COM, so they need Windows, Excel and Python 3.12 with `pywin32`.

Run everything (builds both editions, then every suite):

```powershell
python tools\run_tests.py
```

Or one suite against a build, for example:

```powershell
python tools\tests\test_release_hardening.py "..\dist\main\XL Edge.xlam"
```

The suites are in `tools/tests/`: updater, takeover, release hardening, settings transfer,
Formula Problems, LAMBDA Solver, Workbook Analysis, Model Map, productivity commands, Undo, shortcut keys,
Reconcile Two Lists, Copy Styles, imports, window positions and SHA-256. `undo_keys.py` is run by hand: it
presses the real Ctrl+Z in a visible Excel.

## License

By contributing, you agree that your contribution is licensed under the [MIT License](LICENSE).
