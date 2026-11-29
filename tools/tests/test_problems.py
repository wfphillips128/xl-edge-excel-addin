r"""
Formula Problems: every planted problem is found (and nothing else), a clean
sheet reports nothing, and a 100,000-cell sheet scans quickly.

    python tools\tests\test_problems.py [built .xlam, default dist\main\XL Edge.xlam]
"""
import os, sys, tempfile, time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from vbatest import VbaSession                    # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
FAILS = []


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


def results(s):
    rows = s.run("modProblems.ResultRows")
    return [tuple(r) for r in rows] if rows else []


def main(xlam):
    tmp = tempfile.mkdtemp()
    with VbaSession(workbook=xlam) as s:
        xl = s.xl
        ext = xl.Workbooks.Add()
        ext.Worksheets(1).Range("A1").Value = 42
        ext_path = os.path.join(tmp, "Ext.xlsx")
        ext.SaveAs(ext_path, FileFormat=51)
        ext.Close(False)

        wb = xl.Workbooks.Add()
        while wb.Worksheets.Count < 3:
            wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
        clean, planted, big = wb.Worksheets(1), wb.Worksheets(2), wb.Worksheets(3)
        clean.Name, planted.Name, big.Name = "Clean", "Planted", "Big"

        # ---- a clean model: headers, inputs, consistent formulas, everyday numbers only
        clean.Range("A1:C1").Value = ("Units", "Price", "Revenue")
        for r in range(2, 12):
            clean.Cells(r, 1).Value = r * 10
            clean.Cells(r, 2).Value = 2.5
        clean.Range("C2:C11").Formula = "=A2*B2"
        clean.Range("C12").Formula = "=SUM(C2:C11)"
        clean.Range("D2:D11").Formula = "=ROUND(C2/12,2)"
        clean.Range("E2").Formula = "=SUM($C$2:$C$11)*100%"

        # ---- one of each problem
        planted.Range("A1").Formula = "=1/0"                                   # error value
        for r in range(2, 7):
            planted.Cells(r, 1).Value = r
        planted.Range("B2:B6").Formula = "=A2*2"
        planted.Range("B4").Formula = "=A4+A3"                                 # inconsistent (no number)
        planted.Range("C2").Formula = "=A2*1.05"                               # hard-coded number
        folder, name = os.path.split(ext_path)
        planted.Range("D2").Formula = f"='{folder}\\[{name}]Sheet1'!$A$1"      # external link
        planted.Range("E2").NumberFormat = "@"
        planted.Range("E2").Value = "1234"                                     # number stored as text
        planted.Range("G1:H1").Value = ("Col", "Other")
        planted.Range("G2:G3").Value = ((5,), (6,))
        planted.ListObjects.Add(1, planted.Range("G1:H3"), None, 1).Name = "tblProbe"
        planted.Range("F2").Formula = "=SUM(tblProbe[Col])"                    # NOT external, NOT a number
        xl.Calculate()

        n = s.run("modProblems.ScanWorkbook", wb, "Clean", 31)
        check("clean sheet: no problems reported", n == 0, results(s))

        n = s.run("modProblems.ScanWorkbook", wb, "Planted", 31)
        found = {(r[0], r[2]) for r in results(s)}
        want = {("Error value", "A1"), ("Inconsistent", "B4"), ("Hard-coded number", "C2"),
                ("External link", "D2"), ("Number as text", "E2")}
        for w in sorted(want):
            check(f"planted {w[0]} at {w[1]} is found", w in found)
        check("nothing else is reported (no false hits, structured reference ignored)", found == want,
              sorted(found - want))
        n = s.run("modProblems.ScanWorkbook", wb, "Planted", 4)
        check("rules can be switched off (hard-coded only -> 1 result)", n == 1, results(s))
        check("hard-coded number detail names 1.05", s.run("modProblems.HardCodedNumbers", "=A2*1.05") == "1.05")
        for f, want_hc in [("=SUM(A1:A10)", ""), ("=$B$3*Sheet2!C4", ""), ("=SUM(1:1)", ""), ("=LOG10(A1)", ""),
                           ('=IF(A1>5,"x 7","y")', "5"), ("=A1*5%", "5"), ("=DATE(2026,1,31)", "2026, 31")]:
            got = s.run("modProblems.HardCodedNumbers", f)
            check(f"  number parser: {f} -> '{want_hc}'", got == want_hc, got)

        # ---- 100,000 cells: 10,000 rows x 10 columns, half inputs half formulas
        big.Range("A1:E10000").Value = 1
        big.Range("F1:J10000").Formula = "=A1*2"
        t0 = time.time()
        n = s.run("modProblems.ScanWorkbook", wb, "Big", 31)
        secs = time.time() - t0
        check(f"100,000-cell sheet scanned in {secs:.1f}s with no false hits", n == 0 and secs < 30, (n, secs))
        wb.Close(False)
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else
                  os.path.join(os.environ.get("XLEDGE_TEST_DIST") or os.path.join(PROJECT, "dist-test"), "main", "XL Edge.xlam")))
