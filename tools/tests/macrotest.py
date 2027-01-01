r"""
Shared plumbing for the tests that run XL Edge's commands the way the ribbon does, in a copy of a built add-in.

  CommandSession   opens the copy and swaps three things a hidden test cannot use: message boxes
                   (recorded, answered Yes), "click a range" boxes (answered with zzTest.gPick) and the
                   modPrompts windows (answered from zzTest.gAnswer). Nothing else in the add-in changes.
  s.go(name)       runs a ribbon command;  s.boxes() the messages it showed since the last call.
  s.look(address)  every cell's formula, value, type and formats, read cell by cell. This is written
                   separately from modUndo on purpose: the test must not trust the code it tests.
"""
import os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from vbatest import VbaSession                    # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
DEFAULT = os.path.join(PROJECT, "dist-test", "main", "XL Edge.xlam")
PATCHED = ("modProductivity_Code", "modFinancial_Standards", "modXLEdgeHelpers", "modUndo")
FAILS = []


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)
    return ok


def finish():
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


STUB = r'''
Option Explicit
Public gBoxes As String
Public gSayNo As Boolean
Public gPick As String
Public gAnswer As String
Public gChoice As Long

Public Function zzBox(Optional ByVal prompt As String, Optional ByVal Buttons As Long, Optional ByVal title As String) As VbMsgBoxResult
    gBoxes = gBoxes & "[" & title & ": " & prompt & "]"
    zzBox = IIf((Buttons And 7) = 0, vbOK, IIf(gSayNo, vbNo, vbYes))
End Function
Public Function zzPick(Optional ByVal prompt As String, Optional ByVal title As String, Optional ByVal Default As Variant, Optional ByVal Type_ As Long) As Range
    Set zzPick = ActiveSheet.Range(gPick)
End Function
Public Function Boxes() As String
    Boxes = gBoxes
    gBoxes = ""
End Function
Public Sub Answers(ByVal pick As String, ByVal answer As String, ByVal choice As Long, ByVal sayNo As Boolean)
    gPick = pick: gAnswer = answer: gChoice = choice: gSayNo = sayNo
End Sub

Private Function P(ByVal o As Object, ByVal n As String) As String
    Dim x As Variant
    On Error Resume Next
    x = "err"
    x = CallByName(o, n, VbGet)
    If IsNull(x) Then x = "mixed"
    P = CStr(x) & ";"
End Function
Public Function Look(ByVal addr As String) As String
    Dim c As Range, r As String, x As Variant, o As Object, i As Long, out() As String, n As Long
    ReDim out(1 To ActiveSheet.Range(addr).Cells.Count)
    For Each c In ActiveSheet.Range(addr).Cells
        Set o = c
        r = c.Address(False, False) & " f=" & o.Formula2 & " v=" & TypeName(c.Value2) & ":"
        If IsError(c.Value2) Then r = r & CStr(CLng(c.Value2)) Else r = r & CStr(c.Value2)
        r = r & " q=" & c.PrefixCharacter & " a=" & c.HasArray & o.HasSpill & " nf=" & c.NumberFormat
        r = r & " font=" & P(c.Font, "Name") & P(c.Font, "ThemeFont") & P(c.Font, "Size") & P(c.Font, "Bold") & P(c.Font, "Italic") & P(c.Font, "Underline") & P(c.Font, "Strikethrough") & P(c.Font, "Color") & P(c.Font, "ColorIndex") & P(c.Font, "ThemeColor")
        r = r & " fill=" & P(c.Interior, "Pattern") & P(c.Interior, "Color") & P(c.Interior, "ThemeColor") & P(c.Interior, "PatternColor")
        r = r & " al=" & P(c, "HorizontalAlignment") & P(c, "VerticalAlignment") & P(c, "IndentLevel") & P(c, "WrapText") & P(c, "Orientation") & P(c, "Locked")
        r = r & " bd="
        For Each x In Array(xlLeft, xlRight, xlTop, xlBottom, xlDiagonalDown, xlDiagonalUp)
            r = r & P(c.Borders(x), "LineStyle")
            If c.Borders(x).LineStyle <> xlNone Then r = r & P(c.Borders(x), "Weight") & P(c.Borders(x), "Color")
        Next x
        r = r & " mg=" & c.MergeArea.Address(False, False) & " h=" & c.RowHeight & " w=" & c.ColumnWidth & " st=" & c.Style.Name & " cf=" & c.FormatConditions.Count
        If c.Font.Bold & "" = "" Or IsNull(c.Font.Color) Or IsNull(c.Font.Size) Then
            r = r & " rich="
            For i = 1 To Len(CStr(c.Value2))
                r = r & c.Characters(i, 1).Font.Bold & c.Characters(i, 1).Font.Color & "/" & c.Characters(i, 1).Font.Size & ","
            Next i
        End If
        n = n + 1
        out(n) = r
    Next c
    Look = Join(out, vbLf)
End Function

Public Sub Scene(ByVal ws As Worksheet)
    ' Everything that is easy to lose, in A1:G18.
    Dim i As Long, o As Object
    ws.Activate
    ws.Cells.Clear
    ws.Cells.EntireRow.UseStandardHeight = True
    ws.Columns.ColumnWidth = 9
    ws.Range("A1").Value = "'00123"
    ws.Range("A2").NumberFormat = "@": ws.Range("A2").Value = "00456"
    ws.Range("A3").Value = " two  spaces "
    ws.Range("A4").Value = "mixed Case text"
    ws.Range("A5").Value = "rich words here"
    ws.Range("A5").Characters(1, 4).Font.Bold = True
    ws.Range("A5").Characters(6, 5).Font.Color = 255
    ws.Range("A6").Value = "'=not a formula"
    ws.Range("A7").Value = "'1/2"
    ws.Range("A8").Value = CVErr(xlErrNA)
    ws.Range("A9").Value = True
    ws.Range("B1").Value = -5: ws.Range("B2").Value = 2.5: ws.Range("B3").Value = 1E+15
    ws.Range("B4").Value = 1.23456789: ws.Range("B4").NumberFormat = "$#,##0.00"
    ws.Range("B5").Value = DateSerial(2026, 12, 31)
    ws.Range("B7").Value = 7: ws.Range("B8").Value = -8
    Set o = ws
    ws.Range("C1").Formula = "=SUM(B1:B4)"
    ws.Range("C2").Formula = "=" & ws.Name & "!B1*$B$2"
    ws.Range("C3").Formula = "=TEXT(B2,""00000"")"
    ws.Range("C4").Formula = "=IF(B1>0,""up"",""down"")"
    ws.Range("C5").Formula = "=1/0"
    ws.Range("C6").Formula = "=SUM(B1:B8)*1.5"
    o.Range("D1").Formula2 = "=SEQUENCE(4)*B2"
    ws.Range("E1:E3").FormulaArray = "=B1:B3*2"
    ws.Range("A11:C11").Merge: ws.Range("A11").Value = "merged title": ws.Range("A11").HorizontalAlignment = xlCenter
    ws.Range("A12:B13").Merge: ws.Range("A12").Value = 12
    ws.Range("B1:B4").Font.Color = RGB(0, 0, 204)
    ws.Range("C1:C4").Font.ThemeColor = xlThemeColorAccent2: ws.Range("C1:C4").Font.TintAndShade = 0.4
    ws.Range("A3:B3").Interior.ThemeColor = xlThemeColorAccent1
    ws.Range("B2").Interior.Color = 65535
    ws.Range("B7").Interior.Pattern = xlGray16: ws.Range("B7").Interior.PatternColor = 255
    ws.Range("A2:C2").Borders(xlEdgeBottom).LineStyle = xlDouble
    ws.Range("B4:C5").Borders.LineStyle = xlContinuous: ws.Range("B4:C5").Borders.Color = 255
    ws.Range("A4").IndentLevel = 2: ws.Range("B8").HorizontalAlignment = xlRight
    ws.Range("A6").Font.Name = "Arial": ws.Range("A6").Font.Size = 16
    ws.Range("A7").Font.Italic = True
    ws.Range("C7").Style = "Good"
    ws.Range("A16:C16").Formula = "=B$1+1": ws.Range("A17").Formula = "=A16*2": ws.Range("G18").Value = 1
    ws.Rows(9).RowHeight = 33: ws.Columns(2).ColumnWidth = 14
    ws.Range("B1:B8").FormatConditions.Add xlCellValue, xlLess, "=0"
    ws.Range("B1:B8").FormatConditions(1).Font.Bold = True
End Sub
'''

PROMPTS = r'''
Option Explicit
Option Private Module
Public Function AskText(ByVal title As String, ByVal prompt As String, ByVal startWith As String, ByRef answer As String, Optional ByVal note As String) As Boolean
    answer = zzTest.gAnswer
    AskText = True
End Function
Public Function AskNumber(ByVal title As String, ByVal prompt As String, ByVal startWith As String, ByRef answer As Double, Optional ByVal note As String, Optional ByVal wholeOnly As Boolean, Optional ByVal notZero As Boolean) As Boolean
    answer = CDbl(zzTest.gAnswer)
    AskNumber = True
End Function
Public Function AskChoice(ByVal title As String, ByVal prompt As String, ByVal items As Variant, ByRef picked As Long, Optional ByVal choices As Variant, Optional ByRef choice As Long) As Boolean
    picked = CLng(zzTest.gAnswer)
    choice = zzTest.gChoice
    AskChoice = True
End Function
'''


class CommandSession(VbaSession):
    def __init__(self, xlam=None, watchdog=240):
        super().__init__(workbook=xlam or DEFAULT, watchdog=watchdog)

    def __enter__(self):
        super().__enter__()
        comps = self.wb.VBProject.VBComponents
        commands = []
        for name in PATCHED:
            m = comps(name).CodeModule
            text = m.Lines(1, m.CountOfLines)
            commands += [(name, x) for x in re.findall(r"(?m)^(?:Public )?Sub (\w+)\(control As IRibbonControl\)", text)]
            new = re.sub(r"\bMsgBox\b", "zzTest.zzBox", text)
            new = re.sub(r"Application\.InputBox\(", "zzTest.zzPick(", new).replace("Type:=8)", "Type_:=8)")
            m.DeleteLines(1, m.CountOfLines)
            m.AddFromString(new)
        m = comps("modPrompts").CodeModule
        m.DeleteLines(1, m.CountOfLines)
        m.AddFromString(PROMPTS)
        t = comps.Add(1)
        t.Name = "zzTest"
        t.CodeModule.AddFromString(STUB)
        g = comps.Add(1)
        g.Name = "zzGo"
        g.CodeModule.AddFromString("Public Sub Go(ByVal n As String)\nDim c As IRibbonControl\nSelect Case n\n" + "".join(
            f'Case "{x}": {mod}.{x} c\n' for mod, x in commands) + 'Case Else: Err.Raise 5, , "no such command"\nEnd Select\nEnd Sub\n')
        self.commands = [x for _, x in commands]
        ctl = self.xl.VBE.CommandBars.FindControl(Type=1, Id=578)
        if ctl.Enabled:
            ctl.Execute()
        self.compiled = not self.xl.VBE.CommandBars.FindControl(Type=1, Id=578).Enabled
        self.book = self.xl.Workbooks.Add()
        self.ws = self.book.Worksheets(1)
        self.ws.Name = "Data"
        return self

    def go(self, name, select=None, answer="", choice=1, pick="A1", no=False):
        if select:
            self.ws.Range(select).Select()
        self.run("zzTest.Answers", pick, str(answer), choice, no)
        self.run("zzGo.Go", name)

    def boxes(self):
        return self.run("zzTest.Boxes")

    def look(self, addr):
        return self.run("zzTest.Look", addr).split("\n")

    def scene(self, ws=None):
        self.run("zzTest.Scene", ws or self.ws)

    def undo(self):
        self.run("modUndo.TakeBack")
