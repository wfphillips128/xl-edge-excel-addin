r"""
Model Map: one of each case is planted and must get the right marker (and nothing else
may), the totals tie out, the map workbook is inert, folding hides only identical lines,
painting comes off without a trace, and mapping changes nothing in the model.

    python tools\tests\test_model_map.py [built TEST .xlam, default dist-test\main\XL Edge.xlam]
"""
import os, sys, time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from vbatest import VbaSession                    # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
FAILS = []
M, R, P = "modModelMap.", "modModelMapReport.", "modModelMapPaint."
DOT = "\u00b7"
# An unhandled VBA error would open a dialog nobody can see, so errors come back as text.
WRAPPER = """
Public Function TryBuild(ByVal wb As Workbook, ByVal only As String) As String
    On Error GoTo Failed
    If Len(only) = 0 Then modModelMap.BuildMap wb, Empty Else modModelMap.BuildMap wb, Split(only, "|")
    TryBuild = "ok"
    Exit Function
Failed:
    TryBuild = "ERROR: " & Err.Description
End Function
Public Function TryExport(ByVal maps As Boolean, ByVal fold As Boolean, ByVal labels As Boolean) As String
    On Error GoTo Failed
    TryExport = modModelMapReport.ExportMap(maps, fold, labels).Name
    Exit Function
Failed:
    TryExport = "ERROR: " & Err.Description
End Function
Public Function TryPaint(ByVal wb As Workbook, ByVal markers As Boolean) As String
    Dim s As String
    On Error GoTo Failed
    TryPaint = modModelMapPaint.PaintMap(wb, markers, s) & "|" & s
    Exit Function
Failed:
    TryPaint = "ERROR: " & Err.Description
End Function
Public Function TryRemove(ByVal wb As Workbook) As String
    Dim s As String
    On Error GoTo Failed
    TryRemove = modModelMapPaint.RemovePaint(wb, s) & "|" & s
    Exit Function
Failed:
    TryRemove = "ERROR: " & Err.Description
End Function
Public Function JumpFrom(ByVal c As Range) As String
    Dim done As Boolean
    modModelMapReport.GoToModel c.Worksheet, c, done
    JumpFrom = done & " " & ActiveWorkbook.Name & "!" & ActiveSheet.Name & "!" & ActiveCell.Address(False, False)
End Function
Public Function Rules(ByVal ws As Worksheet) As String
    Dim i As Long
    For i = 1 To ws.Cells.FormatConditions.Count
        Rules = Rules & ws.Cells.FormatConditions(i).Type & " " & ws.Cells.FormatConditions(i).AppliesTo.Address & ";"
    Next i
End Function
Public Function FormPaint(ByVal answer As Long) As String
    Dim f As Object
    modModelMapPaint.TestHook_PaintAnswer answer
    modModelMap.UI_ShowModelMap
    For Each f In VBA.UserForms
        If f.Name = "frmModelMap" Then
            f.Controls("optPaint").Value = True
            f.OnFlatButton "create"
            FormPaint = f.Controls("lblStatus").Caption
            Exit For
        End If
    Next f
    modModelMapPaint.TestHook_PaintAnswer 0
End Function
Public Function FormState() As String
    Dim f As Object, n As Long
    For Each f In VBA.UserForms
        If f.Name = "frmModelMap" Then n = n + 1: FormState = f.ForBook()
    Next f
    FormState = n & " " & FormState
End Function
Public Sub PressMap(ByVal key As String)
    Dim i As Long
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        If VBA.UserForms(i).Name = "frmModelMap" Then VBA.UserForms(i).OnFlatButton key: Exit Sub
    Next i
End Sub
"""


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


def col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def grid(ws):
    """Every non-blank cell of a map tab as {address: text}."""
    u = ws.UsedRange
    v = u.Value if u.Count > 1 else ((u.Value,),)
    return {f"{col(u.Column + j)}{u.Row + i}": x for i, row in enumerate(v) for j, x in enumerate(row) if x not in (None, "")}


def main(xlam):
    with VbaSession(workbook=xlam, watchdog=150) as s:
        xl = s.xl
        t = s.wb.VBProject.VBComponents.Add(1)
        t.Name = "zzTest"
        t.CodeModule.AddFromString(WRAPPER)

        wb = xl.Workbooks.Add()
        names = ("Model", "Data", "Legend", "Long", "Hid den's", "Empty", "Pivot", "Locked")
        while wb.Worksheets.Count < len(names):
            wb.Worksheets.Add()
        for i, n in enumerate(names, 1):
            wb.Worksheets(i).Name = n
        m, d, clash, long_, hid, _, piv, locked = (wb.Worksheets(n) for n in names)

        d.Range("A1:Z3").Value = 4
        d.Range("AB1:AC4").Value = (("Kind", "Amount"), ("a", 1), ("b", 2), ("a", 3))
        clash.Range("A1").Value = "a sheet called Legend"
        hid.Range("A1").Formula2 = "=1+1"
        hid.Visible = 0
        locked.Range("A1:A3").Formula2 = "=ROW()"
        locked.Protect("x")

        # ---- Model
        m.Range("A1").Value = "'+"                                  # a label that reads like a marker
        m.Range("A2").NumberFormat = "@"
        m.Range("A2").Value = "=1+1"                                # text that looks like a formula
        m.Range("A3").Value = "Revenue"
        m.Range("A4").Value = True
        m.Range("A5").Value = "#N/A"                                # a typed error value
        m.Range("A8").Formula2 = "=1/0"
        m.Range("A9").Formula2 = "=A8+1"
        m.Range("A12").Value = 5                                    # used by nothing
        m.Range("C2:N2").Formula2 = "=Data!C$1*2"
        m.Range("G2").Formula2 = "=Data!$A$1"                       # break: different formula
        m.Range("J2").Value = 99                                    # typed over
        m.Range("U2").Formula2 = "=Data!U$1*2"                      # the same formula again, further along
        m.Range("C3:N3").Formula2 = "=Data!C$1*3"
        m.Range("H3").Formula2 = "=Data!H$1*4"                      # break: only a typed number differs
        m.Range("C5:N5").Formula2 = "=Data!C$1*5"
        m.Range("E5:F5").Formula2 = "=Data!$A$2"                    # a break of two cells
        m.Range("C7:R7").Formula2 = "=Data!C$1*6"                   # months, with a quarter total every fourth cell
        for c in "FJNR":
            k = ord(c) - 64
            m.Range(f"{c}7").Formula2 = f"=SUM({col(k - 3)}7:{col(k - 1)}7)"
        m.Range("C10:D20").Formula2 = "=Data!C$1*7"
        m.Range("C15:D15").Formula2 = "=C14-C13"                    # a subtotal-like row of its own
        m.Range("F10:F19").Formula2 = "=Data!$A$1*7.5"
        m.Range("F20").Formula2 = "=SUM(F10:F19)"                   # an ordinary total
        m.Range("H10:H18").Formula2 = "=Data!$A$1*7.6"
        m.Range("H14").Formula2 = "=SUM(H10:H13)"                   # a lone subtotal inside a column
        m.Range("C24:H24").Formula2 = "=Data!C$1*8"
        m.Range("I24").Formula2 = "=Data!$A$3"                      # the end of the line differs
        m.Range("C26:F30").Formula2 = "=Data!C$1*9"
        m.Range("C28:F28").Value = 1                                # a row of inputs across the formulas
        m.Range("C32:H36").Formula2 = "=Data!C$1*10"
        m.Range("D33:F33").Value = 2                                # a pasted patch
        m.Range("C40").Formula2 = "=SEQUENCE(3,4)"
        m.Range("H41").Value = 1
        m.Range("H40").Formula2 = "=SEQUENCE(3)"                    # blocked: #SPILL!
        m.Range("K40:K42").FormulaArray = "=Data!C1:C3*2"
        m.Range("C45:C47").Formula2 = "=SEQUENCE(1,3)"              # a dynamic array copied down
        for c in "KLM":
            m.Range(f"{c}45").FormulaArray = f"=SUM(Data!{c}$1:{c}$2*2)"
        m.Range("P40").Value = 2
        m.Range("Q40").Formula = "=P40*3"
        for r in (41, 42, 43):
            m.Range(f"P{r}").Value = r
        m.Range("P40:Q43").Table(None, m.Range("P40"))
        m.Range("C52:H52").Formula2 = '="n/a"'                       # fixed values are no pattern to break
        m.Range("E52").Formula2 = "=Data!$B$3"
        for i, c in enumerate("CDEFGH"):                            # A B A B A B: layout, not breaks
            m.Range(f"{c}50").Formula2 = "=Data!$B$1" if i % 2 == 0 else "=Data!$B$2"
        m.Range("C2").Interior.Color = 0x00FF00
        m.Range("C3:D3").FormatConditions.Add(1, 5, "3").Interior.Color = 0x0000FF
        m.Range("C2:H9").FormatConditions.AddColorScale(3)

        want = {"A1": "+\u00a0", "A2": "=1+1", "A3": "Revenue", "A4": "b", "A5": "bE", "A8": "*E", "A9": "*E", "A12": "u",
                "U2": "R", "I24": "*", "H40": "#E", "H41": "u", "K40": "{", "K41": "}", "K42": "}",
                "K45": "*", "L45": "<", "M45": "<", "C45": "#", "C46": "#^", "C47": "#^",
                "P40": "n", "P41": "n", "P42": "n", "P43": "n", "Q40": "*", "Q41": "{", "Q42": "}", "Q43": "}",
                "F10": "*", "F20": "*", "H10": "*", "H14": "*", "H15": "R", "C50": "*", "D50": "*"}
        want.update({f"{c}2": "<" for c in "DEFILMN"} | {"C2": "*", "G2": "x", "J2": "!", "H2": "R", "K2": "R"})
        want["I2"] = "<"
        want.update({f"{c}3": "<" for c in "DEFGJKLMN"} | {"C3": "*", "H3": "x", "I3": "R"})
        want.update({f"{c}5": "<" for c in "DHIJKLMN"} | {"C5": "*", "E5": "x", "F5": "x", "G5": "R"})
        want.update({f"{c}7": "<" for c in "DEHILMPQ"} | {"C7": "*", "F7": "*", "G7": "R", "J7": "R", "K7": "R", "N7": "R", "O7": "R", "R7": "R"})
        want.update({f"C{r}": "^" for r in range(11, 21)} | {f"D{r}": "+" for r in range(11, 21)} | {"C10": "*", "D10": "<",
                     "C15": "*", "D15": "<", "C16": "R", "D16": "<"})
        want.update({f"F{r}": "^" for r in range(11, 20)} | {f"H{r}": "^" for r in (11, 12, 13, 16, 17, 18)})
        want.update({f"{c}24": "<" for c in "DEFGH"} | {"C24": "*"})
        for top, bottom, cols in ((26, 30, "CDEF"), (32, 36, "CDEFGH")):
            for r in range(top, bottom + 1):
                for c in cols:
                    want[f"{c}{r}"] = ("*" if c == "C" else "<") if r == top else ("^" if c == "C" else "+")
        want.update({f"{c}28": "u" for c in "CDEF"} | {"C29": "R", "D29": "<", "E29": "<", "F29": "<"})
        want.update({f"{c}33": "!" for c in "DEF"} | {"G33": "^", "D34": "<", "E34": "<", "F34": "<"})
        want.update({f"{c}{r}": DOT for r in (40, 41, 42) for c in "CDEF"} | {"C40": "#"})
        want.update({f"{c}{r}": DOT for r in (45, 46, 47) for c in "DE"})
        want.update({c + "50": "R" for c in "EFGH"} | {"C52": "*", "D52": "<", "E52": "*", "F52": "R", "G52": "<", "H52": "<"})

        # ---- Long: 3,000 identical rows but one; Pivot
        long_.Range("A1:E3000").Formula2 = "=Data!A$1+1"
        long_.Range("C1500").Value = 7
        cache = wb.PivotCaches().Create(1, "Data!R1C28:R4C29")
        pt = cache.CreatePivotTable(piv.Range("B2"), "pt1")
        pt.PivotFields("Kind").Orientation = 1
        pt.AddDataField(pt.PivotFields("Amount"))
        xl.Calculate()
        wb.Saved = True

        t0 = time.time()
        r = s.run("zzTest.TryBuild", wb, "")
        check("the map is built", r == "ok", r)
        if r != "ok":
            return 1
        ties = s.run(M + "MapChecks")
        check("six tie-outs agree", len(ties) == 6 and all(x[3] == 0 for x in ties), ties)
        name = s.run("zzTest.TryExport", True, True, True)
        check("the map workbook is written", not name.startswith("ERROR"), name)
        rep = xl.Workbooks(name)
        print(f"        built and written in {time.time() - t0:.1f}s")
        check("mapping did not change the model", wb.Saved)

        got = grid(rep.Worksheets("Model"))
        wrong = {a: (want.get(a), got.get(a)) for a in sorted(set(want) | set(got)) if want.get(a) != got.get(a)}
        check(f"every marker is right, in the model's own cells ({len(want)})", not wrong, f"(address: wanted, got) {wrong}")
        tabs = [w.Name for w in rep.Worksheets]
        check("a sheet called Legend keeps its name; the report's legend steps aside",
              tabs == ["Map Summary", "Legend (map)", "Review first", "Checklist", "Blocks", "Checks"] + list(names), tabs)
        pg = grid(rep.Worksheets("Pivot"))
        check("PivotTable output has its own marker", len(pg) >= 6 and set(pg.values()) == {"p"}, pg)

        # ---- colors, as shown on screen
        mm = rep.Worksheets("Model")
        fill = lambda a: int(mm.Range(a).DisplayFormat.Interior.Color)
        check("the dynamic array formula and its spill share one color", fill("C40") == fill("D41") == fill("C46"), (fill("C40"), fill("D41")))
        check("copies, new, breaks, errors and labels have different colors",
              len({fill(a) for a in ("D2", "C2", "G2", "A8", "A3", "C40", "K40", "P40", "A12", "U2")}) == 10)
        check("a label that reads like a marker is colored as a label", fill("A1") == fill("A3") != fill("D11"))
        check("the spilled range is outlined", mm.Range("C40").Borders(8).LineStyle == 1 and mm.Range("F42").Borders(9).LineStyle == 1
              and mm.Range("D41").Borders(8).LineStyle != 1)

        # ---- the review list
        rows = [x for x in rep.Worksheets("Review first").UsedRange.Value[4:]]
        rev = {(x[0], x[1]): x for x in rows}
        L = lambda a: rev.get(("Model", a), [None] * 8)
        check("review: typed over, with the formula expected there", L("J2")[2] == 1 and L("J2")[5] == "=Data!J$1*2" and L("J2")[4] == "99", L("J2"))
        check("review: a break says what differs", L("G2")[2] == 2 and "Different formula" in L("G2")[6] and "Only a typed number" in L("H3")[6]
              and L("H3")[5] == "=Data!H$1*3", (L("G2"), L("H3")))
        check("review: errors where they start only", L("A8")[2] == 3 and ("Model", "A9") not in rev and L("H40")[2] == 3, L("A8"))
        check("review: the end of a line, and a row of typed numbers once", L("I24")[2] == 4 and L("C28:F28")[2] == 5, (L("I24"), L("C28:F28")))
        expect = {"J2", "D33", "E33", "F33", "G2", "H3", "E5", "F5", "A8", "H40", "I24", "C28:F28"}
        check("review: nothing else on Model (totals, quarters and alternating columns are not breaks)",
              {a for (sh, a) in rev if sh == "Model"} == expect, {a for (sh, a) in rev if sh == "Model"} ^ expect)
        check("review: most serious first", [x[2] for x in rows] == sorted(x[2] for x in rows))

        # ---- the lists and the summary
        su = rep.Worksheets("Map Summary")
        head = [h for h in su.Range("A9:Y9").Value[0]]
        line = {x[0]: dict(zip(head, x)) for x in su.Range("A10:Y18").Value}
        md = line["Model"]
        check("summary: breaks, typed over, dynamic arrays and spilled cells", (md["Breaks"], md["Typed over"], md["Dynamic array formulas"], md["Spilled cells"])
              == (4, 4, 5, 17), (md["Breaks"], md["Typed over"], md["Dynamic array formulas"], md["Spilled cells"]))
        check("summary: marked on the map = occupied cells, on every line", all(x["Occupied cells"] == x["Marked on the map"] for x in line.values()),
              {k: (x["Occupied cells"], x["Marked on the map"]) for k, x in line.items()})
        check("summary: the readings", md["Reading"] == "Inconsistent" and line["Long"]["Reading"] == "Mixed" and line["Empty"]["Reading"] == "No formulas"
              and line["Locked"]["Reading"] == "Too few to judge", {k: x["Reading"] for k, x in line.items()})
        check("summary: the total line adds up", line["All mapped sheets"]["Formula cells"] == sum(x["Formula cells"] for k, x in line.items() if k != "All mapped sheets"))
        check("summary: says the tie-outs agree", "all 6 agree" in su.Range("A5").Text, su.Range("A5").Text)
        ch = rep.Worksheets("Checklist")
        n = int(line["All mapped sheets"]["Distinct formulas (to read)"])
        check("checklist: one line per distinct formula", ch.Range(f"A{5 + n}").Value and not ch.Range(f"A{6 + n}").Value)
        ch.Range("H6").Value = "Yes"
        check("checklist: progress counts up", ch.Range("A3").Text.startswith(f"Reviewed: 1 of {n} formulas"), ch.Range("A3").Text)

        # ---- folding
        lo = rep.Worksheets("Long")
        vis = [r for r in (1, 2, 3, 1498, 1499, 1500, 1501, 1502, 2999, 3000) if not lo.Rows(r).Hidden]
        check("folding: long identical runs are hidden, the odd row and its neighbors are not",
              {1, 2, 1499, 1500, 1501, 2999, 3000} <= set(vis) and lo.Rows(700).Hidden and lo.Rows(2200).Hidden, vis)
        folded = line["Long"]["Rows folded"]
        area = lo.Range("A1:A3000").SpecialCells(12).Count
        check("folding: the summary's count is what is hidden", folded == 3000 - area and folded > 2900, (folded, area))
        lv = lo.Range("A1:E3000").Value
        shown = set()
        for a in lo.Range("A1:A3000").SpecialCells(12).Areas:
            shown |= set(range(a.Row, a.Row + a.Count))
        bad = [r for r in range(2, 3001) if r not in shown and lv[r - 1] != lv[r - 2]]
        check("folding: every hidden row is identical to the row before it", not bad, bad[:5])

        # ---- the workbook is inert
        live = [w.Name for w in rep.Worksheets if w.Name in names and w.UsedRange.HasFormula is not False]
        lists = [w.Name for w in rep.Worksheets if w.Name in ("Review first", "Blocks") and w.UsedRange.HasFormula is not False]
        check("no formula from the model is live, no links, no macros", not live and not lists and not rep.LinkSources(1) and not rep.HasVBProject, (live, lists))

        # ---- double-click
        j = s.run("zzTest.JumpFrom", mm.Range("G2"))
        check("double-click on the map goes to the model", j == f"True {wb.Name}!Model!G2", j)
        j = s.run("zzTest.JumpFrom", rep.Worksheets("Checklist").Range("D6"))
        check("double-click on a list line goes to the model", j.startswith(f"True {wb.Name}!"), j)
        check("the Reviewed and Comment columns stay for typing", s.run("zzTest.JumpFrom", ch.Range("I6")).startswith("False"))
        check("any other workbook's double-click is left alone", s.run("zzTest.JumpFrom", m.Range("C2")).startswith("False"))
        rep.Close(False)

        # ---- the converter behind "Expected by the pattern", against Excel's own A1 text
        wb.Names.Add("rate", "=Data!$A$1")
        probe, bad = wb.Worksheets("Empty").Range("H12"), []
        for f in ("=A1+$B$2*C$3-$D4", "=SUM(G$1:G11)/1.5E+3", "=SUM(5:5)+SUM($B:$D)+SUM(H:H)", "=Data!A1&\"RC[-1] \"\"R\"\"\"&'Hid den''s'!B2",
                  "=LET(x,A1,R_2,3,x*R_2)", "=ROUND(rate*COUNT(A1:.A9),2)", "=IF(H11>1,LOG10(H10),RAND())", "=SUM(C40#)", "=XFD1048576+A1"):
            probe.Formula2 = f
            back = s.run(M + "TestHook_InA1", probe.Formula2R1C1, 12, 8)
            if back != probe.Formula2:
                bad.append((probe.Formula2, probe.Formula2R1C1, back))
        probe.Clear()
        check("R1C1 to A1 gives Excel's own text", not bad, bad)
        wb.Saved = True

        # ---- some sheets only
        s.run("zzTest.TryBuild", wb, "Legend|Hid den's")
        check("only the chosen sheets are counted, and they tie out", s.run(M + "MapStat", 0, 1) == 1 and all(x[3] == 0 for x in s.run(M + "MapChecks")))
        name = s.run("zzTest.TryExport", True, False, False)
        check("only the chosen sheets are drawn", [w.Name for w in xl.Workbooks(name).Worksheets][6:] == ["Legend", "Hid den's"])
        check("with labels off, text is only marked", xl.Workbooks(name).Worksheets("Legend").Range("A1").Value == "t")
        xl.Workbooks(name).Close(False)
        check("the model is still unchanged", wb.Saved)

        # ---- painting over the model
        def snapshot():
            return (m.UsedRange.Formula2, m.UsedRange.Value2, s.run("zzTest.Rules", m), m.Range("C2").Interior.Color, m.Range("D2").Interior.Color,
                    m.Range("J2").NumberFormat, m.Range("C3").DisplayFormat.Interior.Color, s.run("zzTest.Rules", long_))
        before = snapshot()
        wb.Activate()
        msg = s.run("zzTest.FormPaint", 2)
        check("answering No paints nothing", msg.startswith("Nothing was changed") and snapshot() == before and wb.Saved, msg)
        warn = s.run(P + "PaintWarning", wb)
        check("the prompt recommends read-only or a copy, and says Ctrl+Z will not help", all(x in warn for x in ("read-only", "a copy", "Ctrl+Z")), warn)
        s.run("zzTest.PressMap", "close")
        s.run("zzTest.TryBuild", wb, "")
        r = s.run("zzTest.TryPaint", wb, True)
        check("painting: all but the empty and the protected sheet, which is named", r == "6|Locked (protected)", r)
        look = m.Range("G2").DisplayFormat
        check("painting: colors and markers show, values stay", m.Range("G2").Text == "x" and m.Range("G2").Value == 4 and int(look.Interior.Color) != 0xFFFFFF
              and int(m.Range("C40").DisplayFormat.Interior.Color) == int(m.Range("D41").DisplayFormat.Interior.Color), m.Range("G2").Text)
        r = s.run("zzTest.TryPaint", wb, False)
        n1 = m.Cells.FormatConditions.Count
        s.run("zzTest.TryPaint", wb, False)
        check("painting twice replaces the first paint", m.Cells.FormatConditions.Count == n1 and m.Range("G2").Text == "4")
        r = s.run("zzTest.TryRemove", wb)
        after = snapshot()
        check("removing it: formulas, values, colors and the model's own rules are as before", r == "6|" and after == before,
              (r, [i for i, (a, b) in enumerate(zip(before, after)) if a != b], before[2], after[2]))

        # ---- a quarterly P&L: the totals cut every row into threes, and the odd cells must still be found
        q = xl.Workbooks.Add()
        q.Worksheets.Add()
        w, inp = q.Worksheets(1), q.Worksheets(2)
        w.Name, inp.Name = "P&L", "Inputs"
        inp.Range("A1:P9").Value = 3
        w.Range("D4:O5").Value = 100
        for r, f in {6: "=D4*D5", 7: "=D6*Inputs!$A$1", 8: "=D6-D7", 9: "=Inputs!D$2*1.03", 10: "=Inputs!D$3", 11: "=D6*Inputs!$A$4",
                     12: "=SUM(D9:D11)", 13: "=D8-D12"}.items():
            w.Range(f"D{r}:O{r}").Formula2 = f
        for c, x, y in (("G", "D", "F"), ("K", "H", "J"), ("O", "L", "N")):
            for r in range(4, 14):
                w.Range(f"{c}{r}").Formula2 = f"=SUM({x}{r}:{y}{r})"
        w.Range("I9").Value = 512                                   # May typed over
        w.Range("M11").Formula2 = "=M6*Inputs!$A$5"                 # August points at another input
        w.Range("J7").Value = 77                                    # June typed over, next to the quarter total
        w.Range("D20:K20").Formula2 = "=Inputs!D$1"
        for c in "EGIK":
            w.Range(f"{c}20").Value = 1                             # input, formula, input, formula: layout
        w.Range("D24:F24").Formula2 = "=Inputs!D$1*2"
        w.Range("E24").Value = 5                                    # three cells, the middle one typed: not enough to say
        s.run("zzTest.TryBuild", q, "")
        odd = {f"{col(c)}{r}": s.run(M + "MapMarkerAt", 1, r, c) for r in range(1, 25) for c in range(1, 17)}
        check("quarterly P&L: exactly the odd cells are marked", {a: x for a, x in odd.items() if x in ("x", "!")} == {"I9": "!", "J7": "!", "M11": "x"},
              {a: x for a, x in odd.items() if x in ("x", "!")})
        rep = xl.Workbooks(s.run("zzTest.TryExport", False, False, False))
        want = {x[1]: x[5] for x in rep.Worksheets("Review first").UsedRange.Value if x[0] == "P&L"}
        check("quarterly P&L: the monthly formula is expected, not the quarter total",
              want == {"I9": "=Inputs!I$2*1.03", "J7": "=J6*Inputs!$A$1", "M11": "=M6*Inputs!$A$4"}, want)
        rep.Close(False)
        check("quarterly P&L: tie-outs agree", all(x[3] == 0 for x in s.run(M + "MapChecks")))
        q.Close(False)

        # ---- the window
        wb.Activate()
        s.run(M + "UI_ShowModelMap")
        s.run(M + "UI_ShowModelMap")
        check("a second click keeps one window", s.run("zzTest.FormState") == f"1 {wb.Name}", s.run("zzTest.FormState"))
        books = xl.Workbooks.Count
        s.run("zzTest.PressMap", "create")
        check("Create map opens the new workbook, closes the window and gives the memory back",
              xl.Workbooks.Count == books + 1 and s.run("zzTest.FormState").startswith("0") and s.run(M + "MapReady") is False, s.run("zzTest.FormState"))
        xl.ActiveWorkbook.Close(False)
        e = xl.Workbooks.Add()
        r = s.run("zzTest.TryBuild", e, "")
        name = s.run("zzTest.TryExport", True, True, True)
        check("an empty workbook works", r == "ok" and not name.startswith("ERROR"), (r, name))
        s.run(M + "ReleaseMap")
        for b in list(xl.Workbooks):
            if b.Name != s.wb.Name:
                b.Close(False)
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else
                  os.path.join(os.environ.get("XLEDGE_TEST_DIST") or os.path.join(PROJECT, "dist-test"), "main", "XL Edge.xlam")))
