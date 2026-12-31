r"""
Workbook Analysis: one of each case is planted and must be found in the right cell
(and nowhere else), the worksheet filter only changes what is shown, the totals tie
out, the export is inert text, and nothing in the analysed workbook changes.

    python tools\tests\test_analysis.py [built .xlam, default dist-test\main\XL Edge.xlam]
"""
import os, sys, tempfile, time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from vbatest import VbaSession                    # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
FAILS = []
M = "modWorkbookAnalysis."
ALL = 1000000
# An unhandled VBA error would open a dialog nobody can see and hang the test, so errors come back as text.
WRAPPER = """
Public Function TryAnalyze(ByVal wb As Workbook) As String
    On Error GoTo Failed
    modWorkbookAnalysis.Analyze wb
    TryAnalyze = "ok"
    Exit Function
Failed:
    TryAnalyze = "ERROR: " & Err.Description
End Function
Public Function BoldCount(ByVal formName As String) As Long
    Dim f As Object, c As Object
    Set f = VBA.UserForms.Add(formName)
    For Each c In f.Controls
        If c.Font.Bold Then BoldCount = BoldCount + 1
    Next c
    Unload f
End Function
Public Function Click(ByVal book As String) As String
    On Error GoTo Failed
    If ActiveWorkbook.Name <> book Then Click = "TEST PROBLEM: " & ActiveWorkbook.Name & " is active": Exit Function
    modWorkbookAnalysis.UI_ShowWorkbookAnalysis
    DoEvents
    Click = WindowState()
    Exit Function
Failed:
    Click = "ERROR: " & Err.Description
End Function
Public Function WindowState() As String
    Dim f As Object, n As Long
    For Each f In VBA.UserForms
        If f.Name = "frmWorkbookAnalysis" Then n = n + 1
    Next f
    WindowState = n & " window, " & modWorkbookAnalysis.BookName() & ", " & modWorkbookAnalysis.SelectedCount() & " sheets"
End Function
Public Sub TickOnly(ByVal line As Long)
    Dim f As Object, i As Long
    For Each f In VBA.UserForms
        If f.Name = "frmWorkbookAnalysis" Then
            For i = 0 To f.Controls("lstSheets").ListCount - 1
                f.Controls("lstSheets").Selected(i) = (i = line)
            Next i
        End If
    Next f
End Sub
Public Sub PressClose()
    Dim i As Long
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        If VBA.UserForms(i).Name = "frmWorkbookAnalysis" Then VBA.UserForms(i).OnFlatButton "close"
    Next i
End Sub
"""


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


def item_ids(s):
    """Title -> number, so the test reads in words."""
    ids, pos = {}, 1
    while True:
        i = s.run(M + "ItemOrder", pos)
        if not i:
            return ids
        ids[s.run(M + "ItemTitle", i)] = i
        pos += 1


def main(xlam):
    with VbaSession(workbook=xlam, watchdog=75) as s:
        xl = s.xl
        t = s.wb.VBProject.VBComponents.Add(1)
        t.Name = "zzTest"
        t.CodeModule.AddFromString(WRAPPER)

        def analyze(book, label):
            r = s.run("zzTest.TryAnalyze", book)
            check(f"analysis runs: {label}", r == "ok", r)
            return r == "ok"

        wb = xl.Workbooks.Add()
        for form in ("frmWorkbookAnalysis", "frmSolverOptions"):
            n = s.run("zzTest.BoldCount", form)
            check(f"{form}: only headings and the main button are bold ({n})", 1 <= n <= 12, n)
        while wb.Worksheets.Count < 5:
            wb.Worksheets.Add()
        for i, n in enumerate(("Model", "Data", "Back", "Heavy", "Blank"), 1):
            wb.Worksheets(i).Name = n
        m, d, h, heavy = (wb.Worksheets(n) for n in ("Model", "Data", "Back", "Heavy"))

        # ---- Data: inputs, a table, a hidden row
        d.Range("A1:B1").Value = ("Item", "Amount")
        d.Range("A2:B4").Value = (("a", 10), ("b", 20), ("c", 30))
        d.ListObjects.Add(1, d.Range("A1:B4"), None, 1).Name = "tblData"
        d.Range("D1").Value = 5                                    # used only by a name
        d.Range("D2").Value = 6                                    # used by nothing
        d.Range("D3").Value = 7                                    # used, in a hidden row
        d.Rows(3).Hidden = True
        d.Range("D5").Value = "note"
        wb.Names.Add("Rate", "=Data!$D$1")
        wb.Names.Add("ColAvg", "=LAMBDA(x,SUM(BYCOL(x,LAMBDA(c,AVERAGE(c)))))")   # c is a variable, not a column
        wb.Names.Add("OnPurpose", "=LAMBDA(x,IF(x<0,#NUM!,x))")
        wb.Names.Add("Broken", "=Data!#REF!")
        h.Range("A1").Value = 1
        h.Range("A2").Formula2 = "=A1+1"
        h.Visible = 0

        # ---- Model: one formula per rule, two rows apart so neighbours do not interfere
        F = {"C1": "=Rate", "C3": "=Data!B2*1.05", "C5": "=Data!B2+1", "C7": "=1/Z99", "C9": "=C7", "C11": "=2+3",
             "C13": "=SUM(tblData[Amount])", "C15": "=Data!D3", "C17": "=Back!A1", "C19": "=LEN(Data!D5)", "C21": "=+Data!B2",
             "C23": "=-Data!B2", "C25": "=IF(Data!B2>1,IF(Data!B4>1,Data!B2,Data!B4),Data!B4)", "C27": "=SEQUENCE(3)",
             "C31": "=SUM(Data!B2:B4*Data!B2:B4)", "C33": "=TIME(1,2,3)", "C35": "=DATE(2026,1,2)", "C37": '=Data!B2&"0"',
             "C39": "=Data!B2=Data!B4", "C41": "=ColAvg(Data!B2:B4)", "C43": "=SUM(Data!B2:B8)", "C45": "=LOG10(Data!B2)",
             "C47": "=SUM(Data:Back!A1)", "C49": "=IF(Data!B2>1,1,0)+IF(Data!B4>1,1,0)"}
        for a, f in F.items():
            m.Range(a).Formula2 = f
        m.Range("C33").NumberFormat = "h:mm"
        m.Range("C35").NumberFormat = "yyyy-mm-dd"
        m.Range("C23").NumberFormat = "@"
        m.Range("E27:E28").FormulaArray = "=Data!B2:B3*4"
        m.Range("G1:K1").Formula2 = "=Data!A$1&G3"                  # five alike ...
        m.Range("I1").Formula2 = "=Data!$A$1"                       # ... but one
        m.Range("G5:K5").Formula2 = "=G3&Data!A$1"
        m.Range("I5").Value = 99                                    # typed over
        m.Range("M1").NumberFormat = "@"
        m.Range("M1").Value = "=A1"                                 # text that looks like a formula
        m.Range("M3").Value = "'1,234"
        m.Range("M5").Value = "L01"                                 # NOT a number
        m.Range("M7").Value = 8
        m.Range("M7").Font.Color = 0xFFFFFF
        m.Range("M9").Value = 9
        m.Range("M9").NumberFormat = ";;;"
        m.Range("M11").Locked = False                               # blank, unlocked
        m.Range("M13:N13").Merge()
        m.Range("M15").AddComment("hello")
        m.Range("M17").Validation.Add(1, 1, 1, "1", "10")
        m.Range("M19").FormatConditions.Add(1, 5, "10")
        m.Range("M21").Value = True

        # ---- Heavy: 20,000 running totals (the pattern that makes a naive scan crawl) + 20,000 copies
        heavy.Range("A1:A20000").Value = 1
        heavy.Range("B1:B20000").Formula2 = "=SUM(A$1:A1)"
        heavy.Range("C1:C20000").Formula2 = "=A1*2"
        xl.Calculate()
        wb.Saved = True

        t0 = time.time()
        if not analyze(wb, "planted cases"):
            return 1
        secs = time.time() - t0
        check(f"40,000 formulas with 20,000 running totals in {secs:.1f}s", secs < 20, secs)
        check("the analysed workbook was not changed", wb.Saved)
        ID = item_ids(s)

        def cells(title, sheet="Model"):
            return {r[1] for r in (s.run(M + "ItemRows", ID[title], ALL) or ()) if r[0] == sheet}

        def names_in(title):
            return {r[1] for r in (s.run(M + "ItemRows", ID[title], ALL) or ())}

        def count(title):
            return s.run(M + "CountOf", ID[title])

        G = {"G1", "H1", "J1", "K1"} | {"G5", "H5", "J5", "K5"}
        expect = {
            "With errors": {"C7", "C9"}, "Errors that start here": {"C7"},
            "With unusual typed numbers": {"C3", "C11", "C27", "C33", "C35", "E27"},
            "With typed text": {"C37"}, "With nested IFs": {"C25"},
            "Without cell references": {"C11", "C27", "C33", "C35"},
            "Using blank cells": {"C7", "C43"} | G,
            "Using hidden cells": {"C47", "C15", "C17", "C13", "C31", "C41", "C43", "E27"},
            "Using text cells": {"C47", "C19", "I1", "G1", "H1", "G5", "H5"},
            "Starting with +": {"C21"}, "Starting with -": {"C23"},
            "Spilling formulas": {"C27"}, "Old-style {array} formulas": {"E27"},
            "Array formulas, one result": {"C31", "C41"},
            "Returning dates or times": {"C33", "C35"}, "Returning TRUE or FALSE": {"C39"},
            "Inconsistent": {"I1"}, "Typed over": {"I5"}, "Formatted as text": {"C23", "M1"},
            "Numbers stored as text": {"M3", "C37", "J1", "J5"}, "Invisible cells": {"M7", "M9"}, "Unlocked cells": {"M11"},
            "Merged areas": {"M13:N13"}, "Comments and notes": {"M15"}, "With data validation": {"M17"},
            "With conditional formatting": {"M19"}, "Typed TRUE, FALSE or errors": {"M21"},
            "Filled by array formulas": {"C27:C29", "E27:E28"},
        }
        for title, want in expect.items():
            got = cells(title)
            check(f"{title}: {len(want)}", got == want, {"missing": sorted(want - got), "extra": sorted(got - want)})
        check("inputs used through a name, a table or from a hidden row are 'used'; the spare one is not",
              {"D1", "B2", "B3", "B4", "D3", "D5"} <= cells("Used inputs", "Data") and "D2" in cells("Unused inputs", "Data"),
              sorted(cells("Unused inputs", "Data")))
        check("a LAMBDA variable called c is not read as a column", "C2" not in cells("Cells with dependents"))
        check("name errors: the deleted reference only, not the LAMBDA that returns #NUM! on purpose",
              names_in("Named items with errors") == {"Broken"}, names_in("Named items with errors"))
        check("hidden sheet, hidden row", names_in("Hidden sheets") == {"Back"} and cells("Hidden rows and columns", "Data") == {"3:3"})
        ties = s.run(M + "Reconciliation")
        check("tie-outs agree (whole workbook)", all(t[3] == 0 for t in ties), ties)
        check("a long list is cut, and says so, but its count is complete",
              s.run(M + "ListCut", ID["Copied formulas"]) and count("Copied formulas") >= 40000 - 1
              and not s.run(M + "ListCut", ID["Inconsistent"]), count("Copied formulas"))

        # ---- the filter: what is listed changes, what is "used" does not
        whole = count("All formulas")
        used_data = cells("Used inputs", "Data")
        for k in range(1, 6):
            s.run(M + "SelectSheet", k, k == 2)                     # Data only
        check("filter: only the chosen sheet is listed", {r[0] for r in s.run(M + "ItemRows", ID["Typed numbers and dates"], ALL)} == {"Data"})
        check("filter: formulas and errors on other sheets are not counted", count("All formulas") == 0 and count("With errors") == 0)
        check("filter: inputs used by OTHER sheets are still 'used'", cells("Used inputs", "Data") == used_data and "B2" in used_data)
        check("filter: workbook-level names stay listed", "Rate" in names_in("Named items"))
        check("filter: the scope says FILTERED", s.run(M + "ScopeText").startswith("FILTERED: 1 of 5"), s.run(M + "ScopeText"))
        check("filter: tie-outs still agree", all(t[3] == 0 for t in s.run(M + "Reconciliation")))
        for k in range(1, 6):
            s.run(M + "SelectSheet", k, k != 4)                     # all but Heavy
        check("filter: several sheets can be chosen together", count("All formulas") == whole - 40000, count("All formulas"))

        # ---- export
        t0 = time.time()
        s.run("modAnalysisReport.ExportAnalysis")
        rep = xl.ActiveWorkbook if xl.ActiveWorkbook.Name != wb.Name else xl.Workbooks(xl.Workbooks.Count)
        tabs = [w.Name for w in rep.Worksheets]
        su = rep.Worksheets("Summary")
        vals = [r for r in su.UsedRange.Value]
        check(f"export: Summary first, one sheet per item with results ({len(tabs)} sheets, {time.time() - t0:.1f}s)",
              tabs[:2] == ["Summary", "Checks"] and "Errors" in tabs and "Links" not in tabs, tabs)
        check("export: counts match the window", any(r[0] and r[0].strip() == "All formulas" and r[1] == whole - 40000 for r in vals))
        ck = [r[4] for r in rep.Worksheets("Checks").UsedRange.Value]
        check("export: five tie-outs, all OK, and the Summary says so", ck.count("OK") == 5 and "all 5 agree" in su.Range("A5").Text, ck)
        calc = [f"{w.Name}!{c.Address}" for w in rep.Worksheets if w.Name not in ("Summary", "Checks")
                for c in [w.UsedRange] if c.HasFormula is not False]
        check("export: formulas are written as text, nothing calculates", not calc, calc)
        check("export: no links to other workbooks", not rep.LinkSources(1))
        check("export: a real formula is readable", any(r[2] == "=1/Z99" for r in rep.Worksheets("Errors").UsedRange.Value))
        rep.Close(False)
        check("the analysed workbook is still unchanged", wb.Saved)

        # ---- a worksheet cell cannot reach any of it
        probe = xl.Workbooks.Add()
        for i, f in enumerate(("=BookName()", "=ScopeText()", "=CountOf(7)", "=ExportAnalysis()", "=SheetNames()"), 1):
            try:
                probe.Worksheets(1).Cells(i, 1).Formula = f
            except Exception:
                pass
        got = [probe.Worksheets(1).Cells(i, 1).Text for i in range(1, 6)]
        check("cells cannot call the analysis", all(g in ("#NAME?", "", "0", "#VALUE!") for g in got), got)
        probe.Close(False)

        wb.Close(False)

        # ---- newer syntax: trim references, and LET / LAMBDA variables spelled like a workbook name
        v = xl.Workbooks.Add()
        while v.Worksheets.Count < 2:
            v.Worksheets.Add()
        calc, inp = v.Worksheets(1), v.Worksheets(2)
        calc.Name, inp.Name = "Calc", "In"
        inp.Range("A1:P5").Value = 3
        for nm, col in (("tax", "J"), ("fee", "K"), ("rate", "L"), ("fx", "M"), ("opt", "N"), ("cap", "O"), ("late", "P")):
            v.Names.Add(nm, f"=In!${col}$1")
        v.Names.Add("AddFee", "=LAMBDA(fee,fee+1)")
        for i, f in enumerate((
                "=SUM(In!A1:.A5)", "=SUM(In!$B$1:.$B$5)", "=SUM(In!C1.:C5)", "=SUM(In!D1.:.D5)", "=SUM(In!E:.E)",
                "=SUM(In!F.:.F)", "=LET(tax,2,tax*In!G1)", "=AddFee(In!G2)", "=LET(rate,rate*2,rate)",
                "=LET(fx,LAMBDA(a,a+1),fx(In!G3))", "=LAMBDA(a,[opt],a+IF(ISOMITTED(opt),0,opt))(In!G4)",
                "=LET(a,SUM({1,2,3}),cap,4,a+cap)", "=LET( late , 2, late)+late"), 1):
            calc.Range(f"A{i * 2}").Formula2 = f
        analyze(v, "newer syntax")
        used = cells("Used inputs", "In")
        for cols, what in (("A", "A1:.A5"), ("B", "$B$1:.$B$5"), ("C", "C1.:C5"), ("D", "D1.:.D5"), ("E", "E:.E"), ("F", "F.:.F")):
            check(f"trim reference {what}: all five cells are used", {f"{cols}{r}" for r in range(1, 6)} <= used, sorted(used))
        for cell, what in (("J1", "a LET variable"), ("K1", "a LAMBDA parameter in a name"), ("M1", "a variable holding a LAMBDA"),
                           ("N1", "an optional parameter"), ("O1", "a LET variable after an array constant")):
            check(f"{what} hides the workbook name with the same spelling", cell not in used, sorted(used))
        check("a LET variable's own value can still use the name", "L1" in used)
        check("after the LET closes, the name is the workbook's again", "P1" in used)
        check("the cells those formulas do use are found", {"G1", "G2", "G3", "G4"} <= used, sorted(used))
        check("tie-outs agree (newer syntax)", all(t[3] == 0 for t in s.run(M + "Reconciliation")))
        v.Close(False)

        # ---- names: a LAMBDA is read, never evaluated (evaluating it marks the workbook as changed)
        ex = s.open_copy(os.path.join(PROJECT, "xl-edge", "docs", "guides", "XL-Edge-Example-Bootstrap.xlsx"))
        ex.Saved = True
        analyze(ex, "workbook full of LAMBDA names")
        check("a workbook with LAMBDA names is not marked as changed", ex.Saved)
        ex.Close(False)
        nb = xl.Workbooks.Add()
        w1 = nb.Worksheets(1)
        w1.Name = "Sales (2)"
        w1.Range("A1:A9").Value = 1
        nb.Names.Add("plain", "='Sales (2)'!$A$1")
        nb.Names.Add("dyn", "=OFFSET('Sales (2)'!$A$3,0,0,3,1)")
        w1.Range("C1").Formula2 = "=plain+SUM(dyn)"
        analyze(nb, "names on a sheet with brackets")
        check("a plain name and an OFFSET name still find their cells", cells("Used inputs", "Sales (2)") == {"A1", "A3", "A4", "A5"}, cells("Used inputs", "Sales (2)"))
        nb.Close(False)

        # ---- a What-If data table: only its results are filled by it (Excel's array includes the inputs)
        dt = xl.Workbooks.Add()
        w1 = dt.Worksheets(1)
        w1.Name = "T"
        w1.Range("A1").Value = 2
        w1.Range("B1").Formula = "=A1*3"
        for r in (2, 3, 4):
            w1.Cells(r, 1).Value = r * 10
        w1.Range("A1:B4").Table(None, w1.Range("A1"))
        analyze(dt, "data table")
        check("data table: its inputs are typed numbers, and used", cells("Typed numbers and dates", "T") == {"A1", "A2", "A3", "A4"}
              and cells("Used inputs", "T") == {"A1", "A2", "A3", "A4"}, cells("Used inputs", "T"))
        check("data table: its formula and its first result are formulas, the rest is filled",
              cells("All formulas", "T") == {"B1", "B2"} and count("Filled by array formulas") == 2, cells("All formulas", "T"))
        check("tie-outs agree (data table)", all(t[3] == 0 for t in s.run(M + "Reconciliation")))
        dt.Close(False)

        # ---- empty workbook, protected sheet
        e = xl.Workbooks.Add()
        analyze(e, "empty workbook")
        check("an empty workbook works", s.run(M + "CountOf", ID["Occupied cells"]) == 0)
        e.Worksheets(1).Range("A1").Value = 1
        e.Worksheets(1).Protect("x")
        analyze(e, "protected sheet")
        w = [r[4] for r in s.run(M + "ItemRows", ID["Warnings"], ALL) or ()]
        check("a protected sheet is scanned, and says what could not be read",
              s.run(M + "CountOf", ID["Occupied cells"]) == 1 and any(x.startswith("NOT CHECKED") for x in w), w)
        e.Close(False)
        s.run(M + "Release")

        # ---- the ribbon button clicked again while the window is open (error 91 before 2.45)
        def click(label, book, sheets):
            want = f"1 window, {book.Name}, {sheets} sheets"
            got = s.run("zzTest.Click", book.Name)
            check(label, got == want, f"got {got!r}, expected {want!r}")

        def three_sheets():             # a new workbook is the active one; Activate is unreliable in a hidden Excel
            bk = xl.Workbooks.Add()
            while bk.Worksheets.Count < 3:
                bk.Worksheets.Add()
            return bk

        a = three_sheets()
        click("the button opens the window", a, 3)
        s.run("zzTest.TickOnly", 1)
        click("a second click keeps the one window and its filter", a, 1)
        b = three_sheets()
        click("a click over another workbook moves to that workbook", b, 3)
        s.run("zzTest.PressClose")
        check("closing the window releases the results", s.run(M + "IsReady") is False)
        click("the button works again after closing", b, 3)
        b.Close(False)
        click("and after its workbook was closed under it", a, 3)
        s.run("zzTest.PressClose")
        a.Close(False)
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else
                  os.path.join(os.environ.get("XLEDGE_TEST_DIST") or os.path.join(PROJECT, "dist-test"), "main", "XL Edge.xlam")))
