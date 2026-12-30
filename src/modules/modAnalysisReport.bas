Attribute VB_Name = "modAnalysisReport"
Option Explicit
Option Private Module

' ============================================================================
'  modAnalysisReport
'  Writes the Workbook Analysis results to a NEW workbook: a Summary with every
'  count, the tie-out checks, then one sheet per item that has results.
'  Formulas are written as TEXT, so nothing in the report can calculate, link to
'  another file or run.
' ============================================================================

Private Const HEAD_COLOR As Long = &H467321             ' the XL Edge green (BGR)

' Returns the new workbook (left open and unsaved).
Public Function ExportAnalysis() As Workbook
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim wb As Workbook, ws As Worksheet, pos As Long, id As Long, r As Long, grp As String
    Dim n As Double, ok As Boolean, links As Collection, x As Variant
    Dim errNum As Long, errTxt As String, screenWas As Boolean, eventsWere As Boolean
    If Not modWorkbookAnalysis.IsReady() Then Exit Function

    On Error GoTo CleanExit
    ' Not FastModeOn: that switches the calculation mode, which makes Excel mark every open
    ' workbook as changed, and this tool promises to change nothing.
    screenWas = Application.ScreenUpdating: eventsWere = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Set links = New Collection
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.name = "Summary"
    ws.Range("A1").value = "Workbook Analysis"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.bold = True
    PutText ws.Range("A2"), "Workbook: " & modWorkbookAnalysis.BookName()
    PutText ws.Range("A3"), "Worksheets: " & modWorkbookAnalysis.ScopeText()
    ws.Range("A4").value = "Used and unused inputs are judged over the whole workbook, whatever the filter."
    ws.Range("A4").Font.Italic = True

    r = 6                                               ' row 5 is filled by WriteChecks
    ws.Range("A6:C6").value = Array("Item", "Count", "What it means")
    HeadRow ws.Range("A6:C6")
    pos = 1
    id = modWorkbookAnalysis.ItemOrder(pos)
    Do While id > 0
        If modWorkbookAnalysis.ItemGroup(id) <> grp Then
            grp = modWorkbookAnalysis.ItemGroup(id)
            r = r + 1
            ws.cells(r, 1).value = grp
            ws.cells(r, 1).Font.bold = True
        End If
        r = r + 1
        n = modWorkbookAnalysis.CountOf(id)
        ws.cells(r, 1).value = modWorkbookAnalysis.ItemTitle(id)
        ws.cells(r, 1).IndentLevel = 1
        ws.cells(r, 2).value = n
        ws.cells(r, 3).value = modWorkbookAnalysis.ItemHelp(id)
        If n > 0 And Not modWorkbookAnalysis.CountOnly(id) Then links.Add Array(r, id)
        pos = pos + 1
        id = modWorkbookAnalysis.ItemOrder(pos)
    Loop

    ws.Columns(2).NumberFormat = "#,##0"
    ws.Columns(1).ColumnWidth = 34
    ws.Columns(2).ColumnWidth = 12
    ws.Columns(3).ColumnWidth = 88
    ws.Range("B6").HorizontalAlignment = xlRight
    WriteChecks wb, ws

    For Each x In links
        WriteItem wb, CLng(x(1))
        ws.Hyperlinks.Add Anchor:=ws.cells(CLng(x(0)), 1), Address:="", _
            SubAddress:="'" & modWorkbookAnalysis.ItemTab(CLng(x(1))) & "'!A1", _
            TextToDisplay:=modWorkbookAnalysis.ItemTitle(CLng(x(1)))
    Next x
    ws.Activate
    ws.Calculate
    ok = True
CleanExit:
    errNum = Err.Number: errTxt = Err.description
    On Error Resume Next
    If Not ok And Not wb Is Nothing Then wb.Close False
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWas
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 514, "Workbook Analysis", IIf(errNum = 0, "the report could not be written", errTxt)
    Set ExportAnalysis = wb
End Function

' Tie-outs on their own sheet. The difference is a live formula, so it can be checked.
Private Sub WriteChecks(ByVal wb As Workbook, ByVal su As Worksheet)
    Dim ws As Worksheet, chk As Variant, i As Long, n As Long
    chk = modWorkbookAnalysis.Reconciliation()
    n = UBound(chk, 1)
    Set ws = wb.Worksheets.Add(After:=su)
    ws.name = "Checks"
    ws.Range("A1").value = "Tie-out checks"
    ws.Range("A1").Font.Size = 12
    ws.Range("A1").Font.bold = True
    ws.Range("A3:E3").value = Array("Check", "Left side", "Right side", "Difference", "Result")
    HeadRow ws.Range("A3:E3")
    For i = 1 To n
        ws.cells(3 + i, 1).value = chk(i, 1)
        ws.cells(3 + i, 2).value = chk(i, 2)
        ws.cells(3 + i, 3).value = chk(i, 3)
        ws.cells(3 + i, 4).FormulaR1C1 = "=RC[-2]-RC[-1]"
        ws.cells(3 + i, 5).FormulaR1C1 = "=IF(RC[-1]=0,""OK"",""CHECK"")"
    Next i
    ws.Range("B4").Resize(n, 3).NumberFormat = "#,##0"
    ws.Range("B3:D3").HorizontalAlignment = xlRight
    ws.Columns(1).ColumnWidth = 66
    ws.Range("B:E").ColumnWidth = 13
    su.Range("A5").Formula = "=IF(COUNTIF(Checks!E4:E" & 3 + n & ",""OK"")=" & n & ",""Tie-out checks: all " & n & _
                             " agree."",""TIE-OUT CHECKS DO NOT ALL AGREE: see the Checks sheet."")"
    su.Range("A5").Font.bold = True
    FitWidth su
    FitWidth ws
End Sub

Private Sub FitWidth(ByVal ws As Worksheet)
    On Error Resume Next                                ' no printer installed: printing setup is not essential
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
End Sub

Private Sub WriteItem(ByVal wb As Workbook, ByVal id As Long)
    Dim ws As Worksheet, rows As Variant, n As Long, i As Long, j As Long, note As String
    rows = modWorkbookAnalysis.ItemRows(id, 1000000)
    If Not IsArray(rows) Then Exit Sub
    n = UBound(rows, 1)
    For i = 1 To n
        For j = 1 To 5
            If Len(rows(i, j)) > 32000 Then rows(i, j) = Left$(rows(i, j), 32000)
        Next j
    Next i
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
    ws.name = modWorkbookAnalysis.ItemTab(id)
    ws.Range("A1").value = modWorkbookAnalysis.ItemTitle(id)
    ws.Range("A1").Font.bold = True
    ws.Range("A1").Font.Size = 12
    note = Format$(modWorkbookAnalysis.CountOf(id), "#,##0") & " found.  " & modWorkbookAnalysis.ItemHelp(id)
    If modWorkbookAnalysis.ListCut(id) Then
        note = "LIST CUT: " & Format$(modWorkbookAnalysis.CountOf(id), "#,##0") & " found; at most " & _
               Format$(modWorkbookAnalysis.MAX_LISTED, "#,##0") & " per worksheet are listed below."
        ws.Range("A2").Font.bold = True
    End If
    PutText ws.Range("A2"), note
    PutText ws.Range("A3"), "Worksheets: " & modWorkbookAnalysis.ScopeText()
    ws.Range("A5:E5").value = Array("Worksheet", "Cell or name", "Formula", "Value", "Note")
    HeadRow ws.Range("A5:E5")
    With ws.Range("A6").Resize(n, 5)
        .NumberFormat = "@"                             ' BEFORE the values: text stays text
        .value = rows
        .VerticalAlignment = xlTop
    End With
    ws.Columns(1).ColumnWidth = 24
    ws.Columns(2).ColumnWidth = 24
    ws.Columns(3).ColumnWidth = 60
    ws.Columns(4).ColumnWidth = 24
    ws.Columns(5).ColumnWidth = 60
    ws.Range("A5").Resize(n + 1, 5).AutoFilter
End Sub

Private Sub PutText(ByVal c As Range, ByVal s As String)
    c.NumberFormat = "@"
    c.value = s
End Sub

Private Sub HeadRow(ByVal r As Range)
    r.Font.bold = True
    r.Font.Color = vbWhite
    r.Interior.Color = HEAD_COLOR
End Sub
