r"""
Reconcile Two Lists against an answer key worked out here, in Python, with exact decimals: planted
differences, repeated keys, text and number keys, cents, unusable rows, a flipped sign, 100,000 rows.
Every report must tie to the source totals.

    python tools\tests\test_reconcile.py [built TEST .xlam, default dist-test\main\XL Edge.xlam]
"""
import os, random, sys, time
from collections import defaultdict
from decimal import Decimal
from macrotest import DEFAULT, VbaSession, check, finish

CODE = r'''
Public gOut As Workbook
Public Function Picture(ByVal n As String) As Boolean
    On Error Resume Next
    Picture = Not Application.CommandBars.GetImageMso(n, 16, 16) Is Nothing
End Function
Public Function Go(ByVal a As Range, ByVal ka As Long, ByVal ka2 As Long, ByVal ma As Long, ByVal b As Range, ByVal kb As Long, ByVal kb2 As Long, ByVal mb As Long, _
                   ByVal tol As Double, ByVal flip As Boolean, ByVal loose As Boolean, ByVal zeros As Boolean) As String
    On Error GoTo Bad
    Go = modReconcile.ReconcileLists(a, ka, ka2, ma, b, kb, kb2, mb, tol, flip, loose, zeros)
    If Len(Go) = 0 Then Set gOut = modReconcileReport.ExportReconciliation: Go = "book:" & gOut.Name
    modReconcile.ReleaseReconciliation
    Exit Function
Bad:
    Go = "ERROR " & Err.Number & " " & Err.Description
End Function
Public Function Whole(ByVal r As Range) As String
    Whole = modReconcile.WholeList(r).Address(False, False)
End Function
Public Function Form(ByVal a As Range, ByVal b As Range) As String
    Dim f As frmReconcile
    Set f = New frmReconcile
    f.SetList 1, a
    f.SetList 2, b
    Form = f.KeyColumn(1) & "," & f.SecondKey(1) & "," & f.AmountColumn(1) & "|" & f.KeyColumn(2) & "," & f.SecondKey(2) & "," & f.AmountColumn(2)
    Unload f
End Function
'''
KEEP = os.environ.get("XLEDGE_KEEP_REPORT")        # a path: keep the small report, to look at
D = lambda x: Decimal(repr(float(x)))           # noqa: E731


def grid(ws, cols, top=5):
    """The rows under the header of a report sheet."""
    last = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    if last < top:
        return []
    v = ws.Range(ws.Cells(top, 1), ws.Cells(last, cols)).Value2
    return [list(r) for r in v if any(x is not None for x in r)]


def main(xlam=None):
    with VbaSession(workbook=xlam or DEFAULT, watchdog=115) as s:
        m = s.wb.VBProject.VBComponents.Add(1)
        m.Name = "zzTest"
        m.CodeModule.AddFromString(CODE)
        xl = s.xl
        check("the ribbon picture exists in Excel", s.run("zzTest.Picture", "ReviewCompareAndMerge"))
        src = xl.Workbooks.Add()
        A, other = src.Worksheets(1), xl.Workbooks.Add()
        A.Name = "Ledger"
        B = other.Worksheets(1)

        def put(ws, rows, text_cols=()):
            ws.Cells.Clear()
            for c in text_cols:
                ws.Columns(c).NumberFormat = "@"
            rg = ws.Range(ws.Cells(1, 1), ws.Cells(len(rows), len(rows[0])))
            rg.Value2 = rows
            return rg

        def go(a, ka, ma, b, kb, mb, ka2=0, kb2=0, tol=0.0, flip=False, loose=True, zeros=False):
            r = s.run("zzTest.Go", a, ka, ka2, ma, b, kb, kb2, mb, tol, flip, loose, zeros)
            if not r.startswith("book:"):
                return r, None
            wb = xl.Workbooks(r[5:])
            return r, wb

        RED, GREEN, FILL = 0x2B2BC0, 0x467321, 0xE6E6FD

        def tie(label, wb, verdict=None):
            su = wb.Worksheets("Summary")
            checks = [c for c in su.Range("C22:F22").Value2[0]]
            check(f"{label}: every source row is in the report", su.Range("B23").Value2.startswith("Yes") and checks == [0.0] * 4, (su.Range("B23").Value2, checks))
            # the verdict, worked out again here from the other sheets
            bad = [n for n in ("Amount Differences", "Only in A", "Only in B", "Left Out") if grid(wb.Worksheets(n), 4)]
            a3, color = su.Range("A3").Value2, su.Range("A3").DisplayFormat.Font.Color
            check(f"{label}: the verdict is {'red, not agreeing' if bad else 'green, agreeing'}",
                  a3.startswith("THE LISTS DO NOT AGREE." if bad else "THE LISTS AGREE.") and color == (RED if bad else GREEN), (a3, bad, color))
            marked = [su.Range(f"A{r}").Value2.split(" (")[0].replace("Amount differs", "Amount Differences").replace("Left out", "Left Out")
                      for r in range(14, 19) if su.Range(f"G{r}").DisplayFormat.Interior.Color == FILL]
            check(f"{label}: exactly the lines with differences are marked", marked == bad, (marked, bad))
            if verdict:
                check(f"{label}: the verdict's words", a3.strip() == verdict.strip(), a3)

        # ---- small, by hand
        a = put(A, [("Invoice", "Name", "Amount"), ("INV-1", "x", 100), ("INV-2", "x", 50.10), ("INV-2", "x", 0.20), ("inv-3 ", "x", 7), ("00123", "x", 5),
                    (456, "x", 1), ("INV-9", "x", 9), (None, "x", 3.5), ("INV-T", "x", "12"), ("INV-B", "x", None), (None, None, None), ("INV-Z", "x", 10)], (1,))
        A.Range("C10").NumberFormat = "@"; A.Range("C10").Value2 = "12"
        A.Range("A7").NumberFormat = "General"; A.Range("A7").Value2 = 456
        b = put(B, [("Ref", "Amount"), ("INV-1", 100), ("INV-2", 50.30), ("INV-3", 7.01), (123, 5), ("456", 1), ("INV-8", 8), ("INV-Z", -10)])
        B.Range("A6").NumberFormat = "@"; B.Range("A6").Value2 = "456"
        A.Range("A3:A3").EntireRow.Hidden = True
        r, wb = go(a, 1, 3, b, 1, 2)
        check("small lists: report written", wb is not None, r)
        get = lambda n, c: grid(wb.Worksheets(n), c)                       # noqa: E731
        check("matched: INV-1, INV-2 (50.10 + 0.20 = 50.30) and 456 = \"456\"", sorted(x[0] for x in get("Matched", 8)) == ["456", "INV-1", "INV-2"], get("Matched", 8))
        check("first source rows and counts", [x for x in get("Matched", 8) if x[0] == "INV-2"][0][4:8] == [2, 1, 3, 3], get("Matched", 8))
        check("amount differences, largest first", [(x[0], x[3]) for x in get("Amount Differences", 8)] == [("INV-Z", 20), ("inv-3 ", -0.01)], get("Amount Differences", 8))
        check("only in A / only in B", (sorted(x[0] for x in get("Only in A", 4)), sorted(x[0] for x in get("Only in B", 4))) == (["00123", "INV-9"], ["123", "INV-8"]),
              (get("Only in A", 4), get("Only in B", 4)))
        lo = get("Left Out", 7)
        check("left out: blank key, number stored as text, blank amount", [(x[0], x[1], x[6]) for x in lo] == [
            ("A", 9, "The key is blank"), ("A", 10, "The amount is a number stored as text"), ("A", 11, "The amount is blank")], lo)
        tie("small lists", wb, "THE LISTS DO NOT AGREE. Different amounts: 2 of 9 keys. Only in A: 2. Only in B: 2. Rows left out: 3. In total, A is 24.49 more than B.")
        check("hidden rows are included and counted", wb.Worksheets("Summary").Range("B8").Value2 == 1, wb.Worksheets("Summary").Range("B8").Value2)
        check("the key 00123 is still text in the report", xl.WorksheetFunction.IsText(wb.Worksheets("Only in A").Range("A5")))
        if KEEP:
            wb.SaveCopyAs(KEEP)
        # a broken report must not look fine
        wb.Worksheets("Matched").Range("B5").Value2 = 1
        su = wb.Worksheets("Summary")
        check("a changed figure shows as incomplete, at the top too", su.Range("B23").Value2.startswith("NO") and "INCOMPLETE" in su.Range("A3").Value2, su.Range("A3").Value2)
        wb.Close(False)

        r, wb = go(a, 1, 3, b, 1, 2, tol=0.01, zeros=True)
        check("tolerance 0.01 matches inv-3; leading zeros match 00123", sorted(x[0] for x in grid(wb.Worksheets("Matched"), 8)) == ["00123", "456", "INV-1", "INV-2", "inv-3 "])
        tie("tolerance and zeros", wb); wb.Close(False)
        r, wb = go(a, 1, 3, b, 1, 2, flip=True)
        check("reversed sign: INV-Z 10 matches -10", "INV-Z" in [x[0] for x in grid(wb.Worksheets("Matched"), 8)])
        tie("reversed sign", wb); wb.Close(False)
        r, wb = go(a, 1, 3, b, 1, 2, loose=False)
        check("exact text: inv-3 and INV-3 differ", "INV-3" in [x[0] for x in grid(wb.Worksheets("Only in B"), 4)] and "inv-3 " in [x[0] for x in grid(wb.Worksheets("Only in A"), 4)])
        tie("exact text", wb); wb.Close(False)

        # ---- the verdict. First the case a user met: every key in both lists, amounts that differ
        say = lambda label, la, lb, want, **kw: (lambda wb: (tie(label, wb, want), wb.Close(False)))(   # noqa: E731
            go(put(A, [("K", "Q1")] + la), 1, 2, put(B, [("K", "Q1")] + lb), 1, 2, **kw)[1])
        say("amounts differ", [("a", 8000), ("b", 11494.04), ("c", 5)], [("a", 8000), ("b", 0), ("c", 5)],
            "THE LISTS DO NOT AGREE. Different amounts: 1 of 3 keys. In total, A is 11,494.04 more than B.")
        say("differences that cancel out", [("a", 10), ("b", 20)], [("a", 20), ("b", 10)],
            "THE LISTS DO NOT AGREE. Different amounts: 2 of 2 keys. The grand totals are equal.")
        say("same lists", [("a", 10), ("b", 20)], [("b", 20), ("a", 10)], "THE LISTS AGREE. Keys matched: 2. ")
        say("within the tolerance", [("a", 10), ("b", 20)], [("a", 10.05), ("b", 20)],
            "THE LISTS AGREE. Keys matched within the tolerance: 2. In total, A is 0.05 less than B.", tol=0.05)
        say("only a row left out", [("a", 10), (None, 4)], [("a", 10)],
            "THE LISTS DO NOT AGREE. Rows left out: 1. In total, A is 4.00 more than B.")

        # ---- two keys, one of them a date in another format; errors
        a = put(A, [("Date", "Account", "Amount"), (46000, "Cash", 10), (46000, "Bank", 20), (46001, "Cash", 30), (46002, None, 4), (46003, "Cash", 1)])
        A.Range("A2:A6").NumberFormat = "m/d/yyyy"; A.Range("C6").Formula = "=1/0"
        b = put(B, [("Amt", "Acct", "When"), (10, "Cash", 46000), (21, "Bank", 46000), (30, "Cash", 46001), (4, None, 46002)])
        B.Range("C2:C5").NumberFormat = "dd-mmm-yy"
        r, wb = go(a, 1, 3, b, 3, 1, ka2=2, kb2=2)
        check("two keys with dates", wb is not None and [x[0:2] for x in grid(wb.Worksheets("Matched"), 9)] == [[46000, "Cash"], [46001, "Cash"], [46002, None]], r if wb is None else grid(wb.Worksheets("Matched"), 9))
        check("dates show as dates", wb.Worksheets("Matched").Range("A5").Text == "12/9/2025", wb.Worksheets("Matched").Range("A5").Text)
        check("an error value is left out, with the reason", [x[6] for x in grid(wb.Worksheets("Left Out"), 7)] == ["The amount is an error value"])
        tie("two keys", wb); wb.Close(False)

        # ---- refusals
        for label, kw, want in (("no amount", dict(ma=0), "Choose a key"), ("same column twice", dict(ma=1), "cannot also be"), ("one second key", dict(ka2=2), "for both lists"), ("negative tolerance", dict(tol=-1.0), "negative")):
            args = dict(ka=1, ma=3); args.update({k: v for k, v in kw.items() if k in args}); rest = {k: v for k, v in kw.items() if k not in args}
            r, wb = go(a, args["ka"], args["ma"], b, 3, 1, **rest)
            check(f"refused: {label}", wb is None and want in r, r)
        r, wb = go(a, 1, 3, B.Range("A1:C1"), 3, 1)
        check("refused: a list with headers only", wb is None and "at least one row" in r, r)

        # ---- choosing a list
        check("one cell stands for the block around it", s.run("zzTest.Whole", A.Range("B3")) == "A1:C6")
        t = A.ListObjects.Add(1, A.Range("A1:C6"), None, 1); t.ShowTotals = True
        check("a table's total row is not part of the list", s.run("zzTest.Whole", A.Range("B3")) == "A1:C6", s.run("zzTest.Whole", A.Range("B3")))
        t.Unlist()
        check("whole columns are cut to the used rows", s.run("zzTest.Whole", B.Columns("A:C")) == "A1:C5", s.run("zzTest.Whole", B.Columns("A:C")))

        # ---- 100,000 rows against Python's answer
        rnd = random.Random(247)
        keys = [f"K{i:06d}" for i in range(60000)]
        ra = [(rnd.choice(keys), round(rnd.uniform(-5000, 5000), 2)) for _ in range(100000)]
        rb = [(k.lower() if rnd.random() < .1 else k, v) for k, v in ra if rnd.random() > .01]
        rb = [(k, round(v + .01, 2)) if rnd.random() < .01 else (k, v) for k, v in rb] + [(f"NEW{i}", 1.1) for i in range(500)]
        rnd.shuffle(rb)
        sa, sb = defaultdict(Decimal), defaultdict(Decimal)
        for k, v in ra:
            sa[k] += D(v)
        for k, v in rb:
            sb[k.upper()] += D(v)
        want = {"Matched": {k for k in sa if k in sb and sa[k] == sb[k]}, "Amount Differences": {k for k in sa if k in sb and sa[k] != sb[k]},
                "Only in A": set(sa) - set(sb), "Only in B": set(sb) - set(sa)}
        a, b = put(A, [("Key", "Amount")] + ra), put(B, [("Key", "Amount")] + rb)
        f = s.run("zzTest.Form", a, b)
        check("the window guesses the columns", f == "1,0,2|1,0,2", f)
        t0 = time.time()
        r, wb = go(a, 1, 2, b, 1, 2)
        took = time.time() - t0
        check("100,000 rows: report written", wb is not None, r)
        for n, w in want.items():
            g = grid(wb.Worksheets(n), 4)
            check(f"100,000 rows: {n} is exactly Python's {len(w):,} keys", {x[0].upper() for x in g} == w and len(g) == len(w), len(g))
        g = {x[0].upper(): x for x in grid(wb.Worksheets("Amount Differences"), 4)}
        check("100,000 rows: every difference to the cent", all(round(Decimal(repr(g[k][3])), 2) == sa[k] - sb[k] for k in want["Amount Differences"]))
        tie("100,000 rows", wb)
        print(f"        100,000 rows a side: {took:.1f}s")
        check("100,000 rows in reasonable time", took < 25, took)
        check("the source workbooks were not changed", A.UsedRange.Rows.Count == 100001 and A.Range("A2").Value2 == ra[0][0])
    return finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else None))
