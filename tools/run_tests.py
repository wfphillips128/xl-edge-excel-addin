r"""
Run every add-in test in order: build the release editions and the TEST editions
(hooks kept, into ..\dist-test), a pretend-newer test build for the updater, then
each test in tools\tests. Prints one summary line per test.

    python tools\run_tests.py

Everything runs in its own hidden Excel. The updater tests snapshot and restore
Excel's add-in list in the registry; nothing is installed into your AddIns folder.
"""
import os, subprocess, sys, time

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
PROJECT = os.path.dirname(REPO)
PY = sys.executable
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


def main():
    build = os.path.join(HERE, "build.py")
    tests = os.path.join(HERE, "tests")
    ok = all([
        step("release build, both editions", [build]),
        step("test build, both editions (hooks kept)", [build], {"XLEDGE_TESTS": "1", "XLEDGE_DIST": TEST_DIST}),
        step("test build pretending to be 2.45 (updater)", [build, "--edition", "main"],
             {"XLEDGE_TESTS": "1", "XLEDGE_DIST": NEWER_DIST, "XLEDGE_TEST_VERSION": "2.45"}),
    ])
    if not ok:
        print("builds failed - tests not run")
        return 1
    results = [
        step("release hardening (no hooks, no cell access)", [os.path.join(tests, "test_release_hardening.py")]),
        step("SHA-256 vs hashlib", [os.path.join(tests, "test_sha256.py")]),
        step("updater end to end (local feed)", [os.path.join(tests, "test_update.py"),
             os.path.join(TEST_DIST, "main", "XL Edge.xlam"), os.path.join(NEWER_DIST, "main", "XL Edge.xlam")]),
        step("upgrade from hand-built 2.41, editions kept apart", [os.path.join(tests, "test_takeover.py")]),
        step("Export / Import My Settings round trip", [os.path.join(tests, "test_settings_transfer.py")]),
        step("Formula Problems", [os.path.join(tests, "test_problems.py")]),
        step("LAMBDA Solver (LP, compiler, live formula)", [os.path.join(tests, "test_solver.py"),
             os.path.join(TEST_DIST, "main", "XL Edge.xlam")]),
    ]
    print("\nALL TESTS PASSED" if all(results) else f"\n{results.count(False)} TEST(S) FAILED")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
