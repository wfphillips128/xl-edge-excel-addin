r"""
Run every add-in test in order: build the release editions and the TEST editions
(hooks kept, into ..\dist-test), a pretend-newer test build for the updater, then
each test in tools\tests. Prints one summary line per test.

    python tools\run_tests.py

The builds run at the same time, and so do the tests that share nothing. The two that
change Excel's add-in list in the registry run afterwards, one at a time.
Set XLEDGE_DIST to keep the release builds out of ..\dist (files waiting to be handed out).

Everything runs in its own hidden Excel. The updater tests snapshot and restore
Excel's add-in list in the registry; nothing is installed into your AddIns folder.
"""
import os, subprocess, sys, time
from concurrent.futures import ThreadPoolExecutor

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
PROJECT = os.path.dirname(REPO)
PY = sys.executable
RELEASE_DIST = os.environ.get("XLEDGE_DIST") or os.path.join(PROJECT, "dist")
TEST_DIST = os.path.join(PROJECT, "dist-test")
NEWER_DIST = os.path.join(PROJECT, "dist-test-newer")


def step(label, args, env=None):
    t0 = time.time()
    r = subprocess.run([PY, *args], env=dict(os.environ, **(env or {})), capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    tail = [l for l in r.stdout.splitlines() if "FAIL" in l or "ALL PASSED" in l or "BUILD" in l][-6:]
    print(f"{'PASS' if r.returncode == 0 else 'FAIL'}  {label:46} {time.time() - t0:6.0f}s   " +
          (" | ".join(tail) if r.returncode else ""), flush=True)
    if r.returncode and not tail:
        print(r.stdout[-1500:], r.stderr[-1500:])
    return r.returncode == 0


def together(*steps):
    """Run independent steps at the same time (at most 4 hidden Excels); results in order."""
    with ThreadPoolExecutor(4) as pool:
        return list(pool.map(lambda s: step(*s), steps))


def main():
    build = os.path.join(HERE, "build.py")
    tests = os.path.join(HERE, "tests")
    ok = all(together(
        ("release build, both editions", [build], {"XLEDGE_DIST": RELEASE_DIST}),
        ("test build, both editions (hooks kept)", [build], {"XLEDGE_TESTS": "1", "XLEDGE_DIST": TEST_DIST}),
        ("test build pretending to be 2.48 (updater)", [build, "--edition", "main"],
             {"XLEDGE_TESTS": "1", "XLEDGE_DIST": NEWER_DIST, "XLEDGE_TEST_VERSION": "2.48"}),
    ))
    if not ok:
        print("builds failed - tests not run")
        return 1
    test_xlam = os.path.join(TEST_DIST, "main", "XL Edge.xlam")
    results = together(
        ("LAMBDA Solver (LP, compiler, live formula)", [os.path.join(tests, "test_solver.py"), test_xlam]),
        ("Workbook Analysis", [os.path.join(tests, "test_analysis.py"), test_xlam]),
        ("Workbook Analysis, Company edition", [os.path.join(tests, "test_analysis.py"),
             os.path.join(TEST_DIST, "company", "XL Edge - Company.xlam")]),
        ("Model Map", [os.path.join(tests, "test_model_map.py"), test_xlam]),
        ("Model Map, Company edition", [os.path.join(tests, "test_model_map.py"),
             os.path.join(TEST_DIST, "company", "XL Edge - Company.xlam")]),
        ("release hardening (no hooks, no cell access)", [os.path.join(tests, "test_release_hardening.py"),
             os.path.join(RELEASE_DIST, "main", "XL Edge.xlam")]),
        ("SHA-256 vs hashlib", [os.path.join(tests, "test_sha256.py")]),
        ("Export / Import My Settings round trip", [os.path.join(tests, "test_settings_transfer.py")]),
        ("LAMBDA library import from Excel", [os.path.join(tests, "test_lambda_import.py"), test_xlam]),
        ("windows open over Excel, on its monitor", [os.path.join(tests, "test_window_position.py"), test_xlam]),
        ("Formula Problems", [os.path.join(tests, "test_problems.py")]),
        ("productivity commands (one cell, gaps, text)", [os.path.join(tests, "test_productivity.py"), test_xlam]),
        ("shortcut keys each user chooses", [os.path.join(tests, "test_shortcuts.py"), test_xlam]),
        ("Reconcile Two Lists", [os.path.join(tests, "test_reconcile.py"), test_xlam]),
        ("Copy Styles Between Workbooks", [os.path.join(tests, "test_copy_styles.py"), test_xlam]),
    ) + [
        # on its own: it runs four hidden Excels itself
        step("Undo for every covered command", [os.path.join(tests, "test_undo.py"), test_xlam]),
        step("updater end to end (local feed)", [os.path.join(tests, "test_update.py"),
             test_xlam, os.path.join(NEWER_DIST, "main", "XL Edge.xlam")]),
        step("upgrade from hand-built 2.41, editions kept apart", [os.path.join(tests, "test_takeover.py")]),
    ]
    print("\nALL TESTS PASSED" if all(results) else f"\n{results.count(False)} TEST(S) FAILED")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
