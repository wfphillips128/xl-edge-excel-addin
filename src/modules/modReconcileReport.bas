Attribute VB_Name = "modReconcileReport"
Option Explicit
Option Private Module

' ============================================================================
'  modReconcileReport
'  Writes the result of modReconcile to a NEW workbook: Summary, Amount Differences,
'  Only in A, Only in B, Matched and Left Out.
'
'  The Summary answers two separate questions, with live formulas over the other sheets:
'   1. Do the lists agree? At the top, in red or green. Judged by the keys, not by the
'      total: differences that cancel out still count.
'   2. Is every source row in this report? At the bottom. Compares the report with the
'      row counts and totals read from the two source lists, so a dropped row shows.
' ============================================================================

Private Const RC_HEAD As Long = &H467321               ' the XL Edge green (BGR)
Private Const RC_BAND As Long = &HF8F6F5               ' light gray
Private Const RC_BAD As Long = &H2B2BC0                ' dark red
Private Const RC_BADFILL As Long = &HE6E6FD            ' light red
Private Const TOP_ROW As Long = 4                      ' the header row of each list sheet
Private Const AMT As String = "#,##0.00_);(#,##0.00);0.00_)"
Private Const CNT As String = "#,##0"

Private mTwo As Boolean
Private mFlip As Boolean
Private mNK As Long                                    ' key columns on the list sheets: 1 or 2

Public Function ExportReconciliation() As Workbook
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim wb As Workbook, i As Long, names As Variant, ok As Boolean, errNum As Long, errTxt As String
    Dim screenWas As Boolean, eventsWere As Boolean, tol As Double, loose As Boolean, zeros As Boolean
    On Error GoTo CleanExit
    ' Not FastModeOn: switching the calculation mode makes Excel mark every open workbook as changed.
    screenWas = Application.ScreenUpdating: eventsWere = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modReconcile.GetReconOptions tol, mFlip, loose, zeros, mTwo
    mNK = IIf(mTwo, 2, 1)
    names = Array("Summary", "Amount Differences", "Only in A", "Only in B", "Matched", "Left Out")
    Set wb = Workbooks.Add(xlWBATWorksheet)
    SetPrint wb.Worksheets(1)
    For i = 1 To 5                                     ' a copied sheet brings its print settings along
        wb.Worksheets(1).Copy After:=wb.Worksheets(i)
    Next i
    For i = 0 To 5
        wb.Worksheets(i + 1).name = names(i)
    Next i
    WriteBoth wb.Worksheets(2), 2
    WriteOne wb.Worksheets(3), 1
    WriteOne wb.Worksheets(4), 2
    WriteBoth wb.Worksheets(5), 1
    WriteLeftOut wb.Worksheets(6)
    WriteReconSummary wb.Worksheets(1), tol, loose, zeros
    For i = 6 To 1 Step -1
        wb.Worksheets(i).Activate
        ActiveWindow.DisplayGridlines = False
        If i > 1 Then
            ActiveWindow.SplitRow = TOP_ROW
            ActiveWindow.SplitColumn = 0
            ActiveWindow.FreezePanes = True
        End If
        wb.Worksheets(i).Range("A1").Select
    Next i
    ok = True
CleanExit:
    errNum = Err.Number: errTxt = Err.description
    On Error Resume Next
    If Not ok And Not wb Is Nothing Then wb.Close False
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWas
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 516, modReconcile.RECON_TITLE, IIf(errNum = 0, "the report could not be written", errTxt)
    Set ExportReconciliation = wb
End Function

' ----------------------------------------------------------------------------
'  The list sheets
' ----------------------------------------------------------------------------

' Keys that are in both lists: kind 1 matched, 2 amount differs (largest difference first).
Private Sub WriteBoth(ByVal ws As Worksheet, ByVal kind As Long)
    Dim ids() As Long, size() As Double, n As Long, i As Long, out() As Variant, k As Long
    Dim rA As Long, rB As Long, fA As Long, fB As Long
    CollectIds kind, ids, size, n
    If kind = 2 And n > 1 Then SortDown ids, size, 1, n
    SheetTop ws, IIf(kind = 2, "Amount Differences", "Matched"), _
             IIf(kind = 2, "Keys in both lists whose totals differ by more than the tolerance. Largest difference first.", _
                           "Keys in both lists whose totals agree within the tolerance.")
    HeadKeys ws
    k = mNK
    ws.cells(TOP_ROW, k + 1).Resize(1, 7).value = Array("A amount", "B amount" & IIf(mFlip, " (sign reversed)", ""), "Difference (A - B)", _
                                                        "A rows", "B rows", "First row in A", "First row in B")
    DressHead ws, k + 7
    If n = 0 Then Exit Sub
    WriteKeys ws, ids, n
    ReDim out(1 To n, 1 To 2)
    For i = 1 To n
        out(i, 1) = CDbl(modReconcile.ReconAmount(1, ids(i)))
        out(i, 2) = CDbl(modReconcile.ReconAmount(2, ids(i)))
    Next i
    ws.cells(TOP_ROW + 1, k + 1).Resize(n, 2).Value2 = out
    ws.cells(TOP_ROW + 1, k + 3).Resize(n, 1).FormulaR1C1 = "=ROUND(RC[-2]-RC[-1],6)"
    ReDim out(1 To n, 1 To 4)
    For i = 1 To n
        ReadCounts ids(i), rA, rB, fA, fB
        out(i, 1) = rA: out(i, 2) = rB: out(i, 3) = fA: out(i, 4) = fB
    Next i
    ws.cells(TOP_ROW + 1, k + 4).Resize(n, 4).Value2 = out
    ws.cells(TOP_ROW + 1, k + 1).Resize(n, 3).NumberFormat = AMT
    ws.cells(TOP_ROW + 1, k + 4).Resize(n, 2).NumberFormat = CNT
    ws.cells(TOP_ROW, 1).Resize(n + 1, k + 7).AutoFilter
End Sub

' Keys that are in one list only.
Private Sub WriteOne(ByVal ws As Worksheet, ByVal side As Long)
    Dim ids() As Long, size() As Double, n As Long, i As Long, out() As Variant
    Dim rA As Long, rB As Long, fA As Long, fB As Long, L As String
    L = Chr$(64 + side)
    CollectIds side + 2, ids, size, n
    SheetTop ws, "Only in " & L, "Keys that are in list " & L & " and not in list " & Chr$(67 - side) & "."
    HeadKeys ws
    ws.cells(TOP_ROW, mNK + 1).Resize(1, 3).value = Array(L & " amount" & IIf(side = 2 And mFlip, " (sign reversed)", ""), L & " rows", "First row in " & L)
    DressHead ws, mNK + 3
    If n = 0 Then Exit Sub
    WriteKeys ws, ids, n
    ReDim out(1 To n, 1 To 3)
    For i = 1 To n
        ReadCounts ids(i), rA, rB, fA, fB
        out(i, 1) = CDbl(modReconcile.ReconAmount(side, ids(i)))
        out(i, 2) = IIf(side = 1, rA, rB)
        out(i, 3) = IIf(side = 1, fA, fB)
    Next i
    ws.cells(TOP_ROW + 1, mNK + 1).Resize(n, 3).Value2 = out
    ws.cells(TOP_ROW + 1, mNK + 1).Resize(n, 1).NumberFormat = AMT
    ws.cells(TOP_ROW + 1, mNK + 2).Resize(n, 1).NumberFormat = CNT
    ws.cells(TOP_ROW, 1).Resize(n + 1, mNK + 3).AutoFilter
End Sub

Private Sub WriteLeftOut(ByVal ws As Worksheet)
    Dim c As Collection, x As Variant, out() As Variant, i As Long
    Set c = modReconcile.ReconLeftOut()
    SheetTop ws, "Left Out", "Rows that could not be compared, and why. Fix them in the source and run it again."
    ws.cells(TOP_ROW, 1).Resize(1, 7).value = Array("List", "Row", "Key", "Second key", "The amount cell holds", "Amount", "Reason")
    DressHead ws, 7
    ws.Columns(1).ColumnWidth = 6: ws.Columns(2).ColumnWidth = 10: ws.Columns(5).ColumnWidth = 24: ws.Columns(7).ColumnWidth = 42
    ws.Columns(4).Hidden = Not mTwo
    ws.cells(TOP_ROW, 1).Resize(1, 7).HorizontalAlignment = xlLeft
    ws.cells(TOP_ROW, 2).HorizontalAlignment = xlRight
    ws.cells(TOP_ROW, 6).HorizontalAlignment = xlRight
    ws.Columns(3).IndentLevel = 1
    ws.Columns(7).IndentLevel = 1
    If c.count = 0 Then Exit Sub
    ReDim out(1 To c.count, 1 To 7)
    For Each x In c                                    ' For Each: reading a Collection by number gets slower with every row
        i = i + 1
        out(i, 1) = Chr$(64 + x(0))
        out(i, 2) = x(1)
        out(i, 3) = KeyOut(x(2), 1)
        out(i, 4) = KeyOut(x(3), 2)
        out(i, 5) = Left$(x(4), 250)
        If Not IsEmpty(x(5)) Then out(i, 6) = IIf(x(0) = 2 And mFlip, -x(5), x(5))
        out(i, 7) = x(6)
    Next x
    ws.cells(TOP_ROW + 1, 5).Resize(c.count, 1).NumberFormat = "@"
    FormatKey ws.cells(TOP_ROW + 1, 3).Resize(c.count, 1), 1
    FormatKey ws.cells(TOP_ROW + 1, 4).Resize(c.count, 1), 2
    ws.cells(TOP_ROW + 1, 6).Resize(c.count, 1).NumberFormat = AMT
    ws.cells(TOP_ROW + 1, 1).Resize(c.count, 7).Value2 = out
    ws.cells(TOP_ROW, 1).Resize(c.count + 1, 7).AutoFilter
End Sub

Private Sub CollectIds(ByVal kind As Long, ByRef ids() As Long, ByRef size() As Double, ByRef n As Long)
    Dim i As Long
    ReDim ids(1 To modReconcile.ReconKeys() + 1): ReDim size(1 To modReconcile.ReconKeys() + 1)
    For i = 1 To modReconcile.ReconKeys()
        If modReconcile.ReconKind(i) = kind Then
            n = n + 1
            ids(n) = i
            size(n) = Abs(CDbl(modReconcile.ReconAmount(1, i) - modReconcile.ReconAmount(2, i)))
        End If
    Next i
End Sub

Private Sub SortDown(ByRef ids() As Long, ByRef size() As Double, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, mid As Double, d As Double, t As Long
    i = lo: j = hi: mid = size((lo + hi) \ 2)
    Do While i <= j
        Do While size(i) > mid: i = i + 1: Loop
        Do While size(j) < mid: j = j - 1: Loop
        If i <= j Then
            d = size(i): size(i) = size(j): size(j) = d
            t = ids(i): ids(i) = ids(j): ids(j) = t
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then SortDown ids, size, lo, j
    If i < hi Then SortDown ids, size, i, hi
End Sub

Private Sub ReadCounts(ByVal id As Long, ByRef rA As Long, ByRef rB As Long, ByRef fA As Long, ByRef fB As Long)
    Dim a As Variant, b As Variant
    modReconcile.GetReconKey id, a, b, rA, rB, fA, fB
End Sub

Private Sub WriteKeys(ByVal ws As Worksheet, ByRef ids() As Long, ByVal n As Long)
    Dim out() As Variant, i As Long, k1 As Variant, k2 As Variant, a As Long, b As Long, c As Long, d As Long
    ReDim out(1 To n, 1 To mNK)
    For i = 1 To n
        modReconcile.GetReconKey ids(i), k1, k2, a, b, c, d
        out(i, 1) = KeyOut(k1, 1)
        If mTwo Then out(i, 2) = KeyOut(k2, 2)
    Next i
    FormatKey ws.cells(TOP_ROW + 1, 1).Resize(n, 1), 1
    If mTwo Then FormatKey ws.cells(TOP_ROW + 1, 2).Resize(n, 1), 2
    ws.cells(TOP_ROW + 1, 1).Resize(n, mNK).Value2 = out
End Sub

' Keys are written as text, exactly as they were, so 00123 keeps its zeros. Dates are the
' exception: they stay real dates, in list A's format.
Private Function IsDateKey(ByVal col As Long) As Boolean
    Dim f As String
    f = LCase$(modReconcile.ReconFormat(col))
    If f = "general" Or f = "@" Then Exit Function
    IsDateKey = (InStr(f, "yy") > 0 Or (InStr(f, "d") > 0 And InStr(f, "m") > 0)) And InStr(f, "red") = 0
End Function

Private Function KeyOut(ByVal k As Variant, ByVal col As Long) As Variant
    If IsEmpty(k) Then
        KeyOut = Empty
    ElseIf IsError(k) Then
        KeyOut = "(error value)"
    ElseIf IsDateKey(col) Then
        KeyOut = k
        If VarType(k) = vbString Then If modXLEdgeHelpers.ReadsAsSomethingElse(CStr(k)) Then KeyOut = "'" & k
    Else
        KeyOut = CStr(k)
    End If
End Function

Private Sub FormatKey(ByVal r As Range, ByVal col As Long)
    r.NumberFormat = IIf(IsDateKey(col), modReconcile.ReconFormat(col), "@")       ' BEFORE the values: text stays text
    r.HorizontalAlignment = xlLeft
End Sub

Private Sub SheetTop(ByVal ws As Worksheet, ByVal heading As String, ByVal note As String)
    ws.Range("A1").value = heading
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.bold = True
    ws.Range("A2").value = note
    ws.Range("A2").Font.Color = &H606060
End Sub

Private Sub HeadKeys(ByVal ws As Worksheet)
    ws.cells(TOP_ROW, 1).Resize(1, mNK).NumberFormat = "@"
    ws.cells(TOP_ROW, 1).value = modReconcile.ReconHead(1, 1)
    If mTwo Then ws.cells(TOP_ROW, 2).value = modReconcile.ReconHead(1, 2)
End Sub

Private Sub DressHead(ByVal ws As Worksheet, ByVal cols As Long)
    With ws.cells(TOP_ROW, 1).Resize(1, cols)
        .Font.bold = True
        .Font.Color = vbWhite
        .Interior.Color = RC_HEAD
        .WrapText = True
        .VerticalAlignment = xlCenter
        .EntireRow.rowHeight = 30
    End With
    ws.cells(TOP_ROW, mNK + 1).Resize(1, cols - mNK).HorizontalAlignment = xlRight
    ws.Columns(1).Resize(, cols).ColumnWidth = 15
    ws.Columns(1).ColumnWidth = 26
    If mTwo Then ws.Columns(2).ColumnWidth = 26
End Sub

Private Sub SetPrint(ByVal ws As Worksheet)
    On Error Resume Next                               ' no printer installed: printing setup is not essential
    Application.PrintCommunication = False
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$" & TOP_ROW
    End With
    Application.PrintCommunication = True
End Sub

' ----------------------------------------------------------------------------
'  Summary
' ----------------------------------------------------------------------------
Private Sub WriteReconSummary(ByVal ws As Worksheet, ByVal tol As Double, ByVal loose As Boolean, ByVal zeros As Boolean)
    Dim w As String, n As Long, total As Double, hid As Long, side As Long, a As String, b As String, d As String, head As Variant
    ws.PageSetup.PrintTitleRows = ""
    ws.Range("A1").value = modReconcile.RECON_TITLE
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.bold = True
    ws.Range("A2").value = "Made by XL Edge on " & Format$(Now, "yyyy-mm-dd hh:nn") & ". Amounts are added up per key in each list, then compared."
    ws.Range("A2").Font.Color = &H606060

    ' ---- what was compared
    ws.Range("A4:D4").value = Array("What was compared", "List A", "List B", "")
    ws.Range("A5").value = "Range"
    ws.Range("A6").value = "Key"
    ws.Range("A7").value = "Amount"
    ws.Range("A8").value = "Hidden or filtered rows, included"
    For side = 1 To 2
        modReconcile.GetReconSource side, w, n, total, hid
        ws.cells(5, side + 1).Resize(3, 1).NumberFormat = "@"
        ws.cells(5, side + 1).value = w
        ws.cells(6, side + 1).value = modReconcile.ReconHead(side, 1) & IIf(mTwo, " + " & modReconcile.ReconHead(side, 2), "")
        ws.cells(7, side + 1).value = modReconcile.ReconHead(side, 3) & IIf(side = 2 And mFlip, " (sign reversed)", "")
        ws.cells(8, side + 1).value = hid
        ws.cells(21, IIf(side = 1, 3, 5)).Value2 = n
        ws.cells(21, IIf(side = 1, 4, 6)).Value2 = total
    Next side
    ws.Range("A9").value = "Differences up to this amount count as matched"
    ws.Range("B9").value = tol
    ws.Range("B9").NumberFormat = "#,##0.00####"
    ws.Range("A10").value = "Text in keys"
    ws.Range("B10").value = IIf(loose, "Capitals and extra spaces ignored", "Compared exactly") & IIf(zeros, "; leading zeros ignored", "; 00123 and 123 are different keys")

    ' ---- result, as live formulas over the other sheets
    ws.Range("A13:G13").value = Array("Result", "Keys", "A rows", "A amount", "B rows", "B amount" & IIf(mFlip, " (sign reversed)", ""), "Difference (A - B)")
    a = Letter(mNK + 1): b = Letter(mNK + 2)
    PutBoth ws, 14, "Matched", "Matched"
    PutBoth ws, 15, "Amount differs", "Amount Differences"
    d = "'Only in A'!"
    ws.Range("A16").value = "Only in A"
    ws.Range("B16").formula = "=COUNT(" & d & b & ":" & b & ")"
    ws.Range("C16").formula = "=SUM(" & d & b & ":" & b & ")"
    ws.Range("D16").formula = "=SUM(" & d & a & ":" & a & ")"
    ws.Range("E16:F16").value = 0
    d = "'Only in B'!"
    ws.Range("A17").value = "Only in B"
    ws.Range("B17").formula = "=COUNT(" & d & b & ":" & b & ")"
    ws.Range("C17:D17").value = 0
    ws.Range("E17").formula = "=SUM(" & d & b & ":" & b & ")"
    ws.Range("F17").formula = "=SUM(" & d & a & ":" & a & ")"
    ws.Range("A18").value = "Left out (see that sheet)"
    ws.Range("C18").formula = "=COUNTIF('Left Out'!A:A,""A"")"
    ws.Range("D18").formula = "=SUMIF('Left Out'!A:A,""A"",'Left Out'!F:F)"
    ws.Range("E18").formula = "=COUNTIF('Left Out'!A:A,""B"")"
    ws.Range("F18").formula = "=SUMIF('Left Out'!A:A,""B"",'Left Out'!F:F)"
    ws.Range("A19").value = "Total"
    ws.Range("B19:F19").formula = "=SUM(B14:B18)"
    ws.Range("G14:G19").formula = "=ROUND(D14-F14,6)"

    ' ---- is every source row in this report?
    ws.Range("A21").value = "Read from the source lists"
    ws.Range("A22").value = "Missing from this report"
    ws.Range("C22:F22").formula = "=ROUND(C21-C19,2)"
    ws.Range("A23").value = "Is every source row in this report?"
    ws.Range("B23").formula = "=IF(AND(COUNT(C22:F22)=4,SUMPRODUCT(ABS(C22:F22))=0),""Yes, all rows and amounts"",""NO, do not use this report"")"

    ' ---- do the lists agree? FIXED, not TEXT: TEXT needs other format codes in other countries
    ws.Range("A3").formula = "=IF(LEFT(B23,3)<>""Yes"",""THIS REPORT IS INCOMPLETE. See row 23.""," & _
        "IF(B15+B16+B17+C18+E18=0,""THE LISTS AGREE. Keys matched""&IF(ROUND(G19,2)=0,"""","" within the tolerance"")&"": ""&B14&"". ""," & _
        """THE LISTS DO NOT AGREE. ""&IF(B15>0,""Different amounts: ""&B15&"" of ""&B19&"" keys. "","""")&IF(B16>0,""Only in A: ""&B16&"". "","""")&" & _
        "IF(B17>0,""Only in B: ""&B17&"". "","""")&IF(C18+E18>0,""Rows left out: ""&(C18+E18)&"". "",""""))" & _
        "&IF(ROUND(G19,2)=0,IF(B15+B16+B17+C18+E18=0,"""",""The grand totals are equal.""),""In total, A is ""&FIXED(ABS(G19),2)&IF(G19>0,"" more"","" less"")&"" than B" & _
        IIf(mFlip, " (sign reversed)", "") & "."") )"

    For Each head In Array("A4:C4", "A13:G13")
        With ws.Range(head)
            .Font.bold = True
            .Font.Color = vbWhite
            .Interior.Color = RC_HEAD
        End With
    Next head
    ws.Range("B14:C23").NumberFormat = CNT
    ws.Range("E14:E22").NumberFormat = CNT
    ws.Range("D14:D22").NumberFormat = AMT
    ws.Range("F14:G22").NumberFormat = AMT
    With ws.Range("A3")
        .Font.Size = 12
        .Font.bold = True
        .Font.Color = RC_BAD
        .VerticalAlignment = xlCenter
        .EntireRow.rowHeight = 30
        .FormatConditions.Add(xlExpression, , "=LEFT($A$3,15)=""THE LISTS AGREE""").Font.Color = RC_HEAD
    End With
    ' the lines that keep the lists from agreeing, and the total they add up to
    With ws.Range("A15:G18").FormatConditions.Add(xlExpression, , "=N($B15)+$C15+$E15>0")
        .Interior.Color = RC_BADFILL
        .Font.Color = RC_BAD
    End With
    ws.Range("G19").FormatConditions.Add(xlExpression, , "=ROUND($G$19,2)<>0").Font.Color = RC_BAD
    ws.Range("B13:G13").HorizontalAlignment = xlRight
    ws.Range("A19:G19").Font.bold = True
    ws.Range("A19:G19").Borders(xlEdgeTop).LineStyle = xlContinuous
    ws.Range("A22:G22").Interior.Color = RC_BAND
    ws.Range("A21:G23").Font.Color = &H606060
    ws.Range("A22:G23").FormatConditions.Add(xlExpression, , "=LEFT($B$23,3)<>""Yes""").Font.Color = RC_BAD
    ws.Range("B8:C9").HorizontalAlignment = xlLeft
    ws.Range("B5:C7").WrapText = True
    ws.Range("A5:C10").VerticalAlignment = xlTop
    ws.Columns(1).ColumnWidth = 44
    ws.Columns(2).ColumnWidth = 36
    ws.Columns(3).ColumnWidth = 36
    ws.Range("D:G").ColumnWidth = 20
    ws.Range("5:7").EntireRow.AutoFit                  ' again: the first time, the columns were still narrow
End Sub

Private Sub PutBoth(ByVal ws As Worksheet, ByVal r As Long, ByVal caption As String, ByVal tabName As String)
    Dim t As String
    t = "'" & tabName & "'!"
    ws.cells(r, 1).value = caption
    ws.cells(r, 2).formula = "=COUNT(" & t & Letter(mNK + 4) & ":" & Letter(mNK + 4) & ")"
    ws.cells(r, 3).formula = "=SUM(" & t & Letter(mNK + 4) & ":" & Letter(mNK + 4) & ")"
    ws.cells(r, 4).formula = "=SUM(" & t & Letter(mNK + 1) & ":" & Letter(mNK + 1) & ")"
    ws.cells(r, 5).formula = "=SUM(" & t & Letter(mNK + 5) & ":" & Letter(mNK + 5) & ")"
    ws.cells(r, 6).formula = "=SUM(" & t & Letter(mNK + 2) & ":" & Letter(mNK + 2) & ")"
End Sub

Private Function Letter(ByVal c As Long) As String
    Letter = Chr$(64 + c)
End Function
