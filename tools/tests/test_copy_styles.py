r"""
Copy Styles Between Workbooks: every property is compared here, in Python, in source and copy; all three
answers to a taken name; switches that leave parts out; a protected destination; failures leave nothing behind.

Excel writes a style's font and borders to the ACTIVE workbook, and between two calls from Python it can switch
the active workbook back. So every edit of a style here activates its workbook inside the same macro.

    python tools\tests\test_copy_styles.py [built TEST .xlam, default dist-test\main\XL Edge.xlam]
"""
import sys, time
from macrotest import DEFAULT, VbaSession, check, finish

CODE = r'''
Public gDetails As String
Public gBack As Boolean
Public Function Go(ByVal a As String, ByVal b As String, ByVal names As String, ByVal mode As Long, ByVal act As String) As String
    On Error GoTo Bad
    gBack = False
    Workbooks(act).Activate
    Go = modCopyStyles.CopyStylesTo(Workbooks(a), Workbooks(b), Split(names, "|"), mode, gDetails)
    gBack = (ActiveWorkbook.Name = act)
    Exit Function
Bad:
    Go = "ERROR " & Err.Number & " " & Err.Description
End Function
Public Function Details() As String
    Details = gDetails
End Function
Public Function Back() As Boolean
    Back = gBack
End Function
Public Sub FontSize(ByVal wb As String, ByVal nm As String, ByVal size As Double, ByVal add As Long)
    Dim i As Long
    Workbooks(wb).Activate
    If add = 0 Then Workbooks(wb).Styles(nm).Font.Size = size
    If add = 1 Then Workbooks(wb).Styles.Add(nm).Font.Size = size
    For i = 1 To IIf(add > 1, add, 0)
        Workbooks(wb).Styles.Add(nm & i).Font.Size = size + i Mod 5
    Next i
End Sub
Public Function Form(ByVal a As String, ByVal filter As String) As String
    Dim f As frmCopyStyles, c As Object
    Set f = New frmCopyStyles
    Set c = f.Controls
    c("cboFrom").Value = a
    Form = c("lstStyles").ListCount & "|"
    f.OnFlatButton "all"
    c("txtFilter").Text = filter
    f.OnFlatButton "none"
    c("txtFilter").Text = ""
    Form = Form & c("lblCount").Caption & "|"
    c("chkBuiltIn").Value = True
    Form = Form & (c("lstStyles").ListCount > 20) & "|"
    c("chkBuiltIn").Value = False
    f.OnFlatButton "copy"
    Form = Form & c("txtResult").Text
    Unload f
End Function
Public Function Picture(ByVal n As String) As Boolean
    On Error Resume Next
    Picture = Not Application.CommandBars.GetImageMso(n, 16, 16) Is Nothing
End Function
Public Sub Make(ByVal wb As Workbook)
    Dim s As Style
    wb.Activate
    Set s = wb.Styles.Add("Full")
    s.NumberFormat = "_(#,##0.0%_);[Red](#,##0.0%)"
    s.Font.Name = "Arial": s.Font.Size = 13.5: s.Font.Bold = True: s.Font.Italic = True: s.Font.Underline = xlUnderlineStyleDouble: s.Font.Strikethrough = True: s.Font.Color = RGB(12, 34, 56)
    s.HorizontalAlignment = xlRight: s.VerticalAlignment = xlTop: s.WrapText = True: s.IndentLevel = 2
    s.Borders(xlLeft).LineStyle = xlContinuous: s.Borders(xlLeft).Weight = xlThick: s.Borders(xlLeft).Color = 255
    s.Borders(xlBottom).LineStyle = xlDouble: s.Borders(xlTop).LineStyle = xlDash
    s.Interior.Color = RGB(250, 240, 10)
    s.Locked = False: s.FormulaHidden = True
    Set s = wb.Styles.Add("Theme")
    s.Font.ThemeColor = xlThemeColorAccent2: s.Font.TintAndShade = 0.4: s.Font.ThemeFont = xlThemeFontMajor
    s.Interior.ThemeColor = xlThemeColorAccent5: s.Interior.TintAndShade = -0.25
    s.Borders(xlRight).LineStyle = xlContinuous: s.Borders(xlRight).ThemeColor = xlThemeColorAccent1
    Set s = wb.Styles.Add("Pattern")
    s.Interior.Pattern = xlGray25: s.Interior.PatternColor = 255: s.Interior.Color = RGB(200, 255, 200)
    s.Orientation = 45: s.ShrinkToFit = True
    Set s = wb.Styles.Add("Number only")
    s.NumberFormat = "0.000"
    s.IncludeFont = False: s.IncludeAlignment = False: s.IncludeBorder = False: s.IncludePatterns = False: s.IncludeProtection = False
    Set s = wb.Styles.Add("Sub")
    s.Font.Subscript = True: s.Font.Color = 0
    Set s = wb.Styles.Add("Gradient")
    s.Interior.Pattern = xlPatternLinearGradient
End Sub
'''
ONE = ["IncludeNumber", "IncludeFont", "IncludeAlignment", "IncludeBorder", "IncludePatterns", "IncludeProtection", "NumberFormat", "HorizontalAlignment",
       "VerticalAlignment", "WrapText", "IndentLevel", "Orientation", "ShrinkToFit", "ReadingOrder", "Locked", "FormulaHidden"]
FONT = ["Name", "Size", "Bold", "Italic", "Underline", "Strikethrough", "Superscript", "Subscript", "Color", "ColorIndex", "ThemeColor", "TintAndShade", "ThemeFont"]
FILL = ["Pattern", "Color", "PatternColor", "ThemeColor", "TintAndShade"]


def prop(o, n):
    try:
        v = getattr(o, n)
        return round(v, 4) if isinstance(v, float) else v
    except Exception:
        return "err"


def look(wb, name):
    return look_at(wb.Styles(name))


def look_at(s):                 # a style, or a cell that has one
    d = {n: prop(s, n) for n in ONE}
    d.update({"Font." + n: prop(s.Font, n) for n in FONT})
    d.update({"Fill." + n: prop(s.Interior, n) for n in FILL})
    for side in (-4131, -4152, -4160, -4107, 5, 6):
        b = s.Borders(side)
        ls = prop(b, "LineStyle")
        d[f"Border{side}"] = ls if ls == -4142 else (ls, prop(b, "Weight"), prop(b, "Color"), prop(b, "ThemeColor"))
    return d


def differs(a, b):
    return {k: (a[k], b[k]) for k in a if a[k] != b[k]}


def main(xlam=None):
    with VbaSession(workbook=xlam or DEFAULT, watchdog=100) as s:
        m = s.wb.VBProject.VBComponents.Add(1)
        m.Name = "zzTest"
        m.CodeModule.AddFromString(CODE)
        check("the ribbon picture exists in Excel", s.run("zzTest.Picture", "CellStylesMerge"))
        src, dst, other = (s.xl.Workbooks.Add() for _ in range(3))
        s.run("zzTest.Make", src)
        names = ["Full", "Theme", "Pattern", "Number only", "Sub"]
        before = {n: look(src, n) for n in names}
        f = before["Full"]
        check("the source is what this test meant to make", (f["Font.Name"], f["Font.Size"], f["Font.Bold"], f["NumberFormat"][:3], f["Border-4107"][0])
              == ("Arial", 13.5, True, "_(#", -4119) and dst.Styles.Count == other.Styles.Count, f)
        untouched = lambda: (other.Styles.Count, look(other, "Normal"))             # noqa: E731
        other0 = untouched()
        src.Saved = True

        def go(what, mode, active=src):
            r = s.run("zzTest.Go", src.Name, dst.Name, what, mode, active.Name)
            if not s.run("zzTest.Back"):
                check("the workbook you were in is active again", False, (what, mode))
            return r
        size = lambda wb, nm, n, add=0: s.run("zzTest.FontSize", wb.Name, nm, n, add)   # noqa: E731
        why = lambda: s.run("zzTest.Details")                                       # noqa: E731

        r = go("|".join(names), 1, other)            # neither of the two is active: the hardest case
        check("the workbook you were in is active again, and nothing was written to it", s.run("zzTest.Back") and untouched() == other0)
        check("five styles added", r == "Added 5, replaced 0, already the same 0, kept 0, failed 0.", (r, why()))
        for n in names:
            try:
                d = differs(before[n], look(dst, n))
            except Exception as e:
                d = str(e)
            check(f"{n}: all {len(before[n])} properties match", d == {}, d)
        check("the source workbook was not changed", src.Saved and all(look(src, n) == before[n] for n in names))
        for i, n in enumerate(names, 2):             # the proof that counts: cells that are given the style
            for wb in (src, dst):
                wb.Worksheets(1).Range(f"D{i}").Style = n
            d = differs(look_at(src.Worksheets(1).Range(f"D{i}")), look_at(dst.Worksheets(1).Range(f"D{i}")))
            check(f"{n}: a cell with the style looks the same in both workbooks", d == {}, d)
        r = go("|".join(names), 2)
        check("again: nothing to do", "already the same 5" in r, r)

        r = go("Full|No such style", 1)
        check("a style that is gone is reported, the rest goes on", "already the same 1" in r and "failed 1" in r and "no longer in" in why(), (r, why()))

        size(dst, "Full", 20)
        changed = look(dst, "Full")
        r = go("Full", 1)
        check("taken name, keep: left alone and named", "kept 1" in r and why().startswith("Full: kept") and look(dst, "Full") == changed, (r, why()))
        r = go("Full", 3)
        check("taken name, add: a new name, and the old one left alone", "Added 1" in r and "'Full (2)'" in why() and look(dst, "Full") == changed
              and not differs(before["Full"], look(dst, "Full (2)")), (r, why()))
        r = go("Full", 3)
        check("... twice: the next free name", "'Full (3)'" in why(), why())
        b2 = dst.Worksheets(1).Range("B2")
        b2.Style = "Full"
        size0 = b2.Font.Size
        r = go("Full", 2, other)
        check("taken name, replace: cells that use it follow", "replaced 1" in r and (size0, b2.Font.Size) == (20, 13.5), (r, b2.Style.Name, size0, b2.Font.Size))

        n0 = dst.Styles.Count
        r = go("Gradient", 1)
        check("a gradient fill is reported and leaves nothing behind", "failed 1" in r and "gradient" in why() and dst.Styles.Count == n0, (r, why()))
        size(src, "Normal", 9)
        r = go("Normal", 2)
        check("an Excel style can be replaced when asked", "replaced 1" in r and dst.Styles("Normal").Font.Size == 9, (r, why()))

        check("the source styles are still what they were", all(look(src, n) == before[n] for n in names))

        # a protected destination: whatever Excel allows, the report must be true
        size(src, "Late", 17, 1)
        dst.Worksheets.Add()                         # the protected sheet is not the active one
        locked = dst.Worksheets(2)
        locked.Protect("x")
        n0 = dst.Styles.Count
        r = go("Late|Full", 2)
        check("a protected sheet: nothing copied, and the sheet is named", r.startswith("Nothing was copied") and locked.Name in r and dst.Styles.Count == n0, r)
        locked.Unprotect("x")
        dst.Protect("x", True)
        r = go("Late", 1)
        check("a protected workbook structure does not matter", "Added 1" in r and look(dst, "Late")["Font.Size"] == 17, (r, why()))
        dst.Unprotect("x")

        # the window
        dst.Activate()
        r = s.run("zzTest.Form", src.Name, "Full").split("|")
        check("the window lists the 7 custom styles, keeps ticks while filtering", r[0] == "7" and r[1] == "6 ticked" and r[2] == "True", r)
        check("the window copies and reports", "already the same" in r[3] and "failed 1" in r[3], r[3])

        size(src, "Bulk ", 8, 300)
        t = time.time()
        r = go("|".join(f"Bulk {i}" for i in range(1, 301)), 1)
        print(f"        300 styles: {time.time() - t:.1f}s")
        check("300 styles in reasonable time", r.startswith("Added 300") and time.time() - t < 20, r)
        check("the third workbook was never touched", untouched() == other0)
    return finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else None))
