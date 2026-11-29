r"""
The upgrade path existing users take: a hand-built 2.41 (no modEdition) is still
loaded when 2.42 is installed by hand. 2.42 must take over from the same edition
only, carrying the user's settings across.

    python tools\tests\test_takeover.py

Uses the 10/18 hand-built files in the project folder as the "old" copies and
dist\<edition>\ as the new ones. No AddIns are installed (both are opened as files),
so Excel's add-in list is not touched; XL Edge's own update-state key is restored.
"""
import os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, HERE)
from vbatest import VbaSession                    # noqa: E402
from test_update import snapshot, restore         # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
def old_copy(name):
    """The 10/18 hand-built 2.41 file: in the project folder, or moved to its archive folder."""
    for folder in (PROJECT, os.path.join(PROJECT, "Archieve"), os.path.join(PROJECT, "archive")):
        if os.path.exists(os.path.join(folder, name)):
            return os.path.join(folder, name)
    sys.exit(f"cannot find the hand-built 2.41 {name!r} in the project folder or its archive")


OLD_MAIN = old_copy("XL Edge.xlam")
OLD_CO = old_copy("XL Edge - Company.xlam")
TEST_DIST = os.environ.get("XLEDGE_TEST_DIST") or os.path.join(PROJECT, "dist-test")   # builds made with XLEDGE_TESTS=1
NEW_MAIN = os.path.join(TEST_DIST, "main", "XL Edge.xlam")
NEW_CO = os.path.join(TEST_DIST, "company", "XL Edge - Company.xlam")
FAILS = []


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


def scenario(title, old_path, new_path, expect_takeover):
    print(f"\n{title}")
    with VbaSession(workbook=old_path, keep_name=True) as s:
        old = s.wb.Name
        s.run("AddInStorage.SetConstant", "DEFAULT_COLUMN_WIDTH", 17)
        s.run("AddInStorage.SetCompanyList", ["Northwind", "Contoso"])
        s.run("AddInStorage.UpsertLambda", "fxUpgradeProbe", "=LAMBDA(a, a+1)", "probe")
        n_lambdas = s.run("AddInStorage.LambdaCount")
        new = s.open_copy(new_path, keep_name=False)       # a 2.42 copy beside the 2.41 one
        run = lambda proc, *a: s.xl.Run(f"'{new.Name}'!{proc}", *a)
        run("modUpdate.TestHook_Begin", "")
        took = run("modUpdate.TakeOverFromOlder")
        check(f"takes over: {expect_takeover}", bool(took) == expect_takeover, run("modUpdate.TestHook_Log"))
        if expect_takeover:
            check("  setting carried over", run("AddInStorage.ConstantValue", "DEFAULT_COLUMN_WIDTH") == 17)
            check("  company list carried over", list(run("AddInStorage.CompanyList") or []) == ["Northwind", "Contoso"])
            check("  LAMBDA library carried over", run("AddInStorage.LambdaCount") == n_lambdas
                  and run("AddInStorage.LambdaExists", "fxUpgradeProbe"))
            try:
                s.xl.Workbooks(old)
                gone = False
            except Exception:
                gone = True
            check("  the 2.41 copy was unloaded", gone)
        else:
            check("  the other edition's copy is still loaded", s.xl.Workbooks(old).Name == old)
            check("  this copy's company list untouched", list(run("AddInStorage.CompanyList") or []) != ["Northwind", "Contoso"])


def main():
    snap = snapshot()
    try:
        scenario("Main 2.41 (hand-built) -> Main 2.42", OLD_MAIN, NEW_MAIN, True)
        scenario("Company 2.41 (hand-built) -> Company 2.42", OLD_CO, NEW_CO, True)
        scenario("Company 2.41 loaded, Main 2.42 installed: must NOT take over", OLD_CO, NEW_MAIN, False)
        scenario("Main 2.41 loaded, Company 2.42 installed: must NOT take over", OLD_MAIN, NEW_CO, False)
        print("\nCompany edition never checks for updates")
        with VbaSession(workbook=NEW_CO) as s:
            s.run("modUpdate.TestHook_Begin", "")
            check("Company: CheckForUpdate says 'disabled' (no network)", s.run("modUpdate.CheckForUpdate", True) == "disabled")
            check("Company: edition constants written by the build",
                  (s.run("modEdition.EditionName"), s.run("modEdition.UpdatesEnabled")) == ("Company", False))
    finally:
        restore(snap)
        check("XL Edge update-state key restored", snapshot() == snap)
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main())
