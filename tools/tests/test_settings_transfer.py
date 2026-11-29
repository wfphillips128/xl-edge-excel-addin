r"""
Export My Settings -> change everything -> Import My Settings must give back
exactly what was exported (settings, company list, LAMBDA library), and the
export file must hold the LAMBDAs as TEXT, not as live formulas.

    python tools\tests\test_settings_transfer.py [built .xlam, default dist\main\XL Edge.xlam]
"""
import os, sys, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from vbatest import VbaSession                    # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
FAILS = []


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


def state(s):
    keys = s.run("AddInStorage.ConstantKeys")
    consts = {k: s.run("AddInStorage.ConstantValue", k) for k in keys}
    lambdas = [tuple(x) for x in s.run("modSettingsTransfer.TestHook_Lambdas")]
    return consts, list(s.run("AddInStorage.CompanyList") or []), lambdas


def main(xlam):
    path = os.path.join(tempfile.mkdtemp(), "XL Edge settings.xlsx")
    with VbaSession(workbook=xlam) as s:
        s.run("modUpdate.TestHook_Begin", "")
        s.run("AddInStorage.SetConstant", "DEFAULT_ROW_HEIGHT", 18.5)
        s.run("AddInStorage.SetConstant", "myFooter", 'Footer with "quotes" & ampersand')
        s.run("AddInStorage.SetCompanyList", ["Fabrikam", "Litware", "Tailspin"])
        s.run("AddInStorage.UpsertLambda", "fxRoundTrip", '=LAMBDA(x, IF(x>0, "pos", "neg"))', "round-trip probe")
        before = state(s)
        ok, msg = s.run("modSettingsTransfer.TestHook_Export", path), ""
        check("export writes the file", ok and os.path.exists(path), ok)
        # scramble everything
        s.run("AddInStorage.SetConstant", "DEFAULT_ROW_HEIGHT", 99)
        s.run("AddInStorage.SetConstant", "myFooter", "scrambled")
        s.run("AddInStorage.SetCompanyList", ["Wrong"])
        s.run("AddInStorage.DeleteLambda", "fxRoundTrip")
        check("state really changed before import", state(s) != before)
        out = s.run("modSettingsTransfer.TestHook_Import", path)
        check("import ties out and saves", out.startswith("ok"), out)
        after = state(s)
        check("settings identical after the round trip", after[0] == before[0],
              {k: (before[0][k], after[0].get(k)) for k in before[0] if before[0][k] != after[0].get(k)})
        check("company list identical", after[1] == before[1], (before[1], after[1]))
        check("LAMBDA library identical (names, formulas, descriptions, order)", after[2] == before[2])
    # the file itself: LAMBDAs are text
    import openpyxl
    wb = openpyxl.load_workbook(path)
    ws = wb["LAMBDAs"]
    cells = [ws.cell(r, 2) for r in range(2, ws.max_row + 1)]
    check("export holds LAMBDAs as text, not formulas", all(c.data_type == "s" for c in cells),
          [(c.coordinate, c.data_type) for c in cells if c.data_type != "s"][:3])
    check("export has About / Settings / Companies / LAMBDAs sheets",
          wb.sheetnames == ["About", "Settings", "Companies", "LAMBDAs"], wb.sheetnames)
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else
                  os.path.join(os.environ.get("XLEDGE_TEST_DIST") or os.path.join(PROJECT, "dist-test"), "main", "XL Edge.xlam")))
