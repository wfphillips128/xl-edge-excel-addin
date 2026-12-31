Attribute VB_Name = "modModelMapReport"
Option Explicit
Option Private Module

' ============================================================================
'  modModelMapReport
'  Writes the Model Map to a NEW workbook: a summary, the legend, what to review
'  first, a checklist of every distinct formula, the blocks, the tie-out checks,
'  and one map per worksheet with every cell in the place it has in the model.
'  Formulas are written as TEXT, so nothing here can calculate, link or run.
'
'  HOW THE MAP IS COLORED. Coloring half a million cells one by one takes minutes.
'  Instead the markers are written in one go, and ten conditional formats turn each
'  marker into its color.
'
'  DOUBLE-CLICK. The new workbook holds no macros. Each sheet carries a small label
'  (a custom property) saying which model it belongs to; XL Edge listens for
'  double-clicks and, on a sheet with that label, goes to the cell in the model.
' ============================================================================

Private Const MAP_HEAD As Long = &H467321              ' the XL Edge green (BGR)
Private Const TAG_NAME As String = "XLEdgeMap"
Private Const FOLD_OVER As Long = 12                   ' longer identical runs are folded ...
Private Const FOLD_START As Long = 3                   ' ... after their first 3 lines
Private Const FOLD_END As Long = 2                     ' ... and before their last 2
Private Const MAX_BLOCK_ROWS As Long = 100000
Private Const MAX_OUTLINES As Long = 2000              ' borders around spilled ranges, per sheet

Private mNames(1 To 6) As String                       ' tab names in use: Summary, Legend, Review, Checklist, Blocks, Checks

' withMaps = False: the lists only, when the map itself is painted over the model.
Public Function ExportMap(ByVal withMaps As Boolean, ByVal fold As Boolean, ByVal labels As Boolean) As Workbook
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim wb As Workbook, ws As Worksheet, k As Long, sheets As Long, book As String, folded() As Long
    Dim errNum As Long, errTxt As String, screenWas As Boolean, eventsWere As Boolean, ok As Boolean
    Dim name As String, mapped As Boolean, r0 As Long, c0 As Long, nr As Long, nc As Long, last As Worksheet
    If Not modModelMap.MapReady() Then Exit Function

    On Error GoTo CleanExit
    ' Not FastModeOn: switching the calculation mode makes Excel mark every open workbook as changed.
    screenWas = Application.ScreenUpdating: eventsWere = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    modModelMap.GetMapBook book, sheets
    ReDim folded(1 To sheets, 1 To 2)
    Set wb = Workbooks.Add(xlWBATWorksheet)
    PickNames sheets
    ' Page setup asks the printer driver and takes about a second a sheet; a copied sheet brings its own along.
    PrintWide wb.Worksheets(1)
    Set ws = wb.Worksheets(1)
    For k = 1 To 6
        If k > 1 Then Set ws = AddTab(wb, ws)
        ws.name = mNames(k)
    Next k
    If withMaps Then
        Set last = ws
        For k = 1 To sheets
            modModelMap.GetMapSheet k, name, mapped, r0, c0, nr, nc
            If mapped Then
                Set last = AddTab(wb, last)
                last.name = name
                If nr > 0 Then DrawMap last, k, r0, c0, nr, nc, fold, labels, folded(k, 1), folded(k, 2)
                Tag last, "M|" & book & "|" & name
                last.Tab.Color = ReadingColor(modModelMap.MapReading(k))
            End If
        Next k
    End If
    WriteLegend wb.Worksheets(mNames(2)), withMaps
    WriteReview wb.Worksheets(mNames(3)), book
    WriteChecklist wb.Worksheets(mNames(4)), book
    WriteBlocks wb.Worksheets(mNames(5)), book
    WriteMapChecks wb.Worksheets(mNames(6))
    WriteSummary wb.Worksheets(mNames(1)), book, sheets, withMaps, folded
    wb.Worksheets(1).Activate
    ok = True
CleanExit:
    errNum = Err.Number: errTxt = Err.description
    On Error Resume Next
    If Not ok And Not wb Is Nothing Then wb.Close False
    Application.EnableEvents = eventsWere
    Application.ScreenUpdating = screenWas
    On Error GoTo 0
    If Not ok Then Err.Raise vbObjectError + 515, "Model Map", IIf(errNum = 0, "the map could not be written", errTxt)
    Set ExportMap = wb
End Function

' A copy of the last report tab, which is still empty at this point. (Copy returns nothing: find it by place.)
Private Function AddTab(ByVal wb As Workbook, ByVal after As Worksheet) As Worksheet
    Dim blank As Long
    blank = IIf(wb.Worksheets.count < 6, 1, 6)
    wb.Worksheets(blank).Copy After:=after
    Set AddTab = wb.Worksheets(after.Index + 1)
End Function

' The map tabs keep the model's own names, so the report's tabs step aside when a name is taken.
Private Sub PickNames(ByVal sheets As Long)
    Dim i As Long, k As Long, n As Long, want As Variant, s As String, taken As Boolean
    Dim name As String, mapped As Boolean, a As Long, b As Long, c As Long, d As Long
    want = Array("Map Summary", "Legend", "Review first", "Checklist", "Blocks", "Checks")
    For i = 1 To 6
        s = want(i - 1): n = 1
        Do
            taken = False
            For k = 1 To sheets
                modModelMap.GetMapSheet k, name, mapped, a, b, c, d
                If StrComp(name, s, vbTextCompare) = 0 Then taken = True
            Next k
            If taken Then n = n + 1: s = want(i - 1) & " (map" & IIf(n > 2, " " & n - 1, "") & ")"
        Loop While taken
        mNames(i) = s
    Next i
End Sub

' ----------------------------------------------------------------------------
'  One map
' ----------------------------------------------------------------------------
Private Sub DrawMap(ByVal ws As Worksheet, ByVal k As Long, ByVal r0 As Long, ByVal c0 As Long, ByVal nr As Long, ByVal nc As Long, _
                    ByVal fold As Boolean, ByVal labels As Boolean, ByRef foldedRows As Long, ByRef foldedCols As Long)
    Dim code() As Byte, t() As String, out() As Variant, i As Long, j As Long, m As Long, all As String, s As String
    Dim kind() As Byte, pat() As Long, usedBy() As Long, v As Variant, words As Long, full As Long, wide As Long
    Dim area As Range, a() As Long, n As Long, x As Long
    modModelMap.GetMapCodes k, code
    modModelMap.GetMarkerTexts t
    all = " " & Join(t, " ") & " "
    If labels Then modWorkbookAnalysis.GetSheetCells k, kind, pat, usedBy, v
    ReDim out(1 To nr, 1 To nc)
    ws.cells.Font.Size = 8
    ws.cells.ColumnWidth = 2.7
    For j = 1 To nc
        words = 0: full = 0: wide = 0
        For i = 1 To nr
            m = code(i, j)
            If m > 0 Then
                full = full + 1
                out(i, j) = t(m)
                If m = modModelMap.MK_TEXT And labels Then
                    s = Left$(Trim$(Replace(Replace(CStr(v(i, j)), vbLf, " "), vbCr, " ")), 60)
                    ' A label that reads like a marker gets a hard space, so it is not colored as one.
                    If Len(s) > 0 Then
                        If InStr(1, all, " " & s & " ", vbBinaryCompare) > 0 Then s = s & ChrW$(160)
                        out(i, j) = s
                        words = words + 1
                        If Len(s) > wide Then wide = Len(s)
                    End If
                End If
            End If
        Next i
        If words * 2 > full And wide > 3 Then ws.Columns(c0 + j - 1).ColumnWidth = IIf(wide > 24, 20, wide * 0.8 + 1)
    Next j
    Set area = ws.cells(r0, c0).Resize(nr, nc)
    area.NumberFormat = "@"                            ' BEFORE the values: text stays text
    area.value = out
    ColorRules area, t
    modModelMap.GetSpillAreas k, a, n
    For x = 1 To n
        If x > MAX_OUTLINES Then Exit For
        ws.Range(ws.cells(a(1, x), a(2, x)), ws.cells(a(3, x), a(4, x))).BorderAround xlContinuous, xlMedium
    Next x
    If fold Then
        foldedRows = FoldLines(ws, code, nr, nc, r0, True)
        foldedCols = FoldLines(ws, code, nr, nc, c0, False)
        If foldedRows > 0 Then ws.Outline.ShowLevels 1
        If foldedCols > 0 Then ws.Outline.ShowLevels , 1
    End If
    ws.Activate
    ActiveWindow.Zoom = 85
    ActiveWindow.DisplayGridlines = False
    ws.cells(r0, c0).Select
End Sub

' One rule per color. " < ^ + " holds the markers of that color; a cell matches when its text,
' with a space on each side, is found there (FIND, unlike SEARCH, tells x from X).
Private Sub ColorRules(ByVal area As Range, ByRef t() As String)
    Dim m As Long, x As Long, fill As Long, ink As Long, fill2 As Long, s As String, first As String, fc As FormatCondition
    Dim meaning As String, done(0 To 63) As Boolean, list As String
    first = area.cells(1, 1).Address(False, False)
    For m = 1 To modModelMap.MK_LAST
        list = list & " " & t(m + modModelMap.MK_ERROR)
    Next m
    modModelMap.GetMarkerLook modModelMap.MK_ERROR + 1, fill, ink, meaning
    AddRule area, first, list, fill, ink
    For m = 1 To modModelMap.MK_LAST
        If Not done(m) Then
            modModelMap.GetMarkerLook m, fill, ink, meaning
            s = ""
            For x = m To modModelMap.MK_LAST
                modModelMap.GetMarkerLook x, fill2, ink, meaning
                If fill2 = fill Then s = s & " " & t(x): done(x) = True
            Next x
            AddRule area, first, s, fill, ink
        End If
    Next m
    ' Everything left is a text label.
    modModelMap.GetMarkerLook modModelMap.MK_TEXT, fill, ink, meaning
    Set fc = area.FormatConditions.Add(xlExpression, , "=LEN(" & first & ")>0")
    fc.Interior.Color = fill
End Sub

Private Sub AddRule(ByVal area As Range, ByVal first As String, ByVal list As String, ByVal fill As Long, ByVal ink As Long)
    Dim fc As FormatCondition
    Set fc = area.FormatConditions.Add(xlExpression, , "=ISNUMBER(FIND("" ""&" & first & "&"" "",""" & list & " ""))")
    fc.Interior.Color = fill
    fc.Font.Color = ink
    fc.StopIfTrue = True
End Sub

' Groups the middle of every long run of identical rows (or columns). Only lines whose markers are
' the same as the line before them are ever hidden. Returns how many.
Private Function FoldLines(ByVal ws As Worksheet, ByRef code() As Byte, ByVal nr As Long, ByVal nc As Long, _
                           ByVal at0 As Long, ByVal byRow As Boolean) As Long
    Dim x As Long, y As Long, n As Long, m As Long, start As Long, same As Boolean, a As Long, b As Long
    n = IIf(byRow, nr, nc): m = IIf(byRow, nc, nr)
    start = 1
    For x = 2 To n + 1
        same = (x <= n)
        If same Then
            For y = 1 To m
                If byRow Then
                    If code(x, y) <> code(x - 1, y) Then same = False: Exit For
                Else
                    If code(y, x) <> code(y, x - 1) Then same = False: Exit For
                End If
            Next y
        End If
        If Not same Then
            If x - start > FOLD_OVER Then
                a = at0 + start - 1 + FOLD_START: b = at0 + x - 2 - FOLD_END
                If byRow Then ws.Range(ws.Rows(a), ws.Rows(b)).Group Else ws.Range(ws.Columns(a), ws.Columns(b)).Group
                FoldLines = FoldLines + b - a + 1
            End If
            start = x
        End If
    Next x
End Function

Private Sub Tag(ByVal ws As Worksheet, ByVal text As String)
    ws.CustomProperties.Add TAG_NAME, text
End Sub

Private Function ReadingColor(ByVal reading As String) As Long
    Select Case reading
        Case "Consistent": ReadingColor = RGB(112, 173, 71)
        Case "Mixed": ReadingColor = RGB(255, 192, 0)
        Case "Inconsistent": ReadingColor = RGB(214, 69, 65)
        Case "Mostly one-off": ReadingColor = RGB(157, 195, 230)
        Case Else: ReadingColor = RGB(191, 191, 191)
    End Select
End Function

' ----------------------------------------------------------------------------
'  Summary: one line per sheet, a total line of live formulas on top
' ----------------------------------------------------------------------------
Private Sub WriteSummary(ByVal ws As Worksheet, ByVal book As String, ByVal sheets As Long, ByVal withMaps As Boolean, ByRef folded() As Long)
    Const TOP As Long = 9                              ' heading row; the total is the row below it
    Dim k As Long, r As Long, c As Long, last As Long, name As String, mapped As Boolean, r0 As Long, c0 As Long, nr As Long, nc As Long
    Dim heads As Variant, stats As Variant, x As Variant, notes As Collection, a As Long, b As Long, share As String, col As String
    Title ws, "Model Map", "Workbook: " & book
    heads = Array("Worksheet", "Reading", "Occupied cells", "Marked on the map", "Formula cells", "Distinct formulas (to read)", _
                  "Copied %", "Blocks", "One-cell blocks", "Largest block (cells)", "In blocks of 2+ %", _
                  "Rows with 2+ formulas", "One formula across", "One formula across %", "Breaks", "Typed over", "Showing errors", _
                  "Dynamic array formulas", "Spilled cells", "Filled by spills %", "Old arrays and data tables", "Filled by those", _
                  "Rows folded", "Columns folded", "In blocks of 2+ (cells)")
    stats = Array(0, 0, modModelMap.ST_OCCUPIED, 0, modModelMap.ST_FORMULAS, modModelMap.ST_DISTINCT, 0, modModelMap.ST_BLOCKS, _
                  modModelMap.ST_SINGLE, modModelMap.ST_LARGEST, 0, modModelMap.ST_ROWS, modModelMap.ST_ROWSONE, 0, modModelMap.ST_BREAKS, _
                  modModelMap.ST_OVER, modModelMap.ST_ERRORS, modModelMap.ST_ANCHORS, modModelMap.ST_SPILLED, 0, modModelMap.ST_OLDARRAYS, _
                  modModelMap.ST_OLDFILL, 0, 0, modModelMap.ST_INBLOCKS)
    For c = 0 To UBound(heads)
        ws.cells(TOP, c + 1).value = heads(c)
    Next c
    MapHead ws.cells(TOP, 1).Resize(1, UBound(heads) + 1)
    r = TOP + 1
    For k = 1 To sheets
        modModelMap.GetMapSheet k, name, mapped, r0, c0, nr, nc
        If mapped Then
            r = r + 1
            PlainText ws.cells(r, 1), name
            If withMaps Then ws.Hyperlinks.Add ws.cells(r, 1), "", "'" & Replace(name, "'", "''") & "'!A1"
            ws.cells(r, 2).value = modModelMap.MapReading(k)
            ws.cells(r, 2).Interior.Color = ReadingColor(modModelMap.MapReading(k))
            For c = 0 To UBound(stats)
                If stats(c) > 0 Then ws.cells(r, c + 1).value = modModelMap.MapStat(k, stats(c))
            Next c
            If withMaps And nr > 0 Then
                ws.cells(r, 4).Formula = "=COUNTA('" & Replace(name, "'", "''") & "'!" & ws.cells(r0, c0).Resize(nr, nc).Address(False, False) & ")"
            Else
                ws.cells(r, 4).value = modModelMap.MapStat(k, modModelMap.ST_OCCUPIED)
            End If
            ws.cells(r, 23).value = folded(k, 1): ws.cells(r, 24).value = folded(k, 2)
        End If
    Next k
    last = r
    r = TOP + 1
    ws.cells(r, 1).value = "All mapped sheets"
    ws.cells(r, 2).value = modModelMap.MapReading(0)
    ws.cells(r, 2).Interior.Color = ReadingColor(modModelMap.MapReading(0))
    For c = 3 To UBound(heads) + 1
        col = modProblems.ColumnLetters(c)
        If last > r Then ws.cells(r, c).Formula = "=" & IIf(c = 10, "MAX", "SUM") & "(" & col & r + 1 & ":" & col & last & ")"
    Next c
    share = "(E" & r & "+S" & r & "+V" & r & ")"
    ws.Range("G" & r & ":G" & last).Formula = "=IF(E" & r & "=0,"""",1-F" & r & "/E" & r & ")"
    ws.Range("K" & r & ":K" & last).Formula = "=IF(" & share & "=0,"""",Y" & r & "/" & share & ")"
    ws.Range("N" & r & ":N" & last).Formula = "=IF(L" & r & "=0,"""",M" & r & "/L" & r & ")"
    ws.Range("T" & r & ":T" & last).Formula = "=IF(" & share & "=0,"""",S" & r & "/" & share & ")"
    ws.Range("C" & r & ":Y" & last).NumberFormat = "#,##0"
    For Each x In Array("G", "K", "N", "T")
        ws.Range(x & r & ":" & x & last).NumberFormat = "0.0%"
    Next x
    ws.Rows(r).Font.bold = True
    ws.cells(TOP, 1).Resize(1, UBound(heads) + 1).WrapText = True
    ws.Rows(TOP).VerticalAlignment = xlBottom
    ws.Range("C" & TOP & ":Y" & TOP).HorizontalAlignment = xlRight
    ws.Columns(1).ColumnWidth = 30: ws.Columns(2).ColumnWidth = 16
    ws.Range("C:Y").ColumnWidth = 11
    ws.Columns(25).Hidden = True                       ' only feeds the percentage in column K

    ws.Range("A4").Formula = "=""To read: ""&TEXT(F" & r & ",""#,##0"")&"" distinct formulas instead of ""&TEXT(E" & r & ",""#,##0"")&"" formula cells.  Spilled cells need no reading of their own: ""&TEXT(S" & r & ",""#,##0"")&""."""
    ws.Range("A4").Font.bold = True
    ws.Range("A5").Formula = "=IF(COUNTIF('" & mNames(6) & "'!E4:E9,""OK"")=6,""Tie-out checks: all 6 agree."",""TIE-OUT CHECKS DO NOT ALL AGREE: see the " & mNames(6) & " sheet."")"
    ws.Range("A6").value = "Reading (a guide, not a verdict): Consistent = no breaks or typed-over cells, and at least " & Format$(modModelMap.READ_GOOD_SHARE, "0%") & _
        " of calculated cells in blocks of 2 or more.  Inconsistent = " & modModelMap.READ_BAD_COUNT & " or more breaks and typed-over cells, and " & _
        Format$(modModelMap.READ_BAD_BREAKS, "0%") & " or more of formula cells.  Mostly one-off = under " & Format$(modModelMap.READ_ONEOFF_SHARE, "0%") & _
        " in blocks (usual for summary and check sheets).  Mixed = in between.  Under " & modModelMap.READ_MIN_CELLS & " calculated cells: no reading."
    ws.Range("A7").value = "Consistent means the pattern holds, not that the formula is right.  Double-click a cell on a map or a list to go to it in the model (needs XL Edge, and the model open)."
    modWorkbookAnalysis.GetTotals a, b, notes
    r = last + 2
    For Each x In notes
        ws.cells(r, 1).value = x
        ws.cells(r, 1).Font.bold = True
        r = r + 1
    Next x
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.FreezePanes = False
    ws.cells(TOP + 1, 3).Select
    ActiveWindow.FreezePanes = True
    ws.Range("A1").Select
End Sub

Private Sub WriteLegend(ByVal ws As Worksheet, ByVal withMaps As Boolean)
    Dim t() As String, m As Long, r As Long, fill As Long, ink As Long, meaning As String, x As Variant
    Title ws, "Legend", "Each occupied cell has one marker. The marker carries the meaning, so the map also works in black and white."
    ws.Range("A4:B4").value = Array("Marker", "Meaning")
    MapHead ws.Range("A4:B4")
    modModelMap.GetMarkerTexts t
    r = 4
    For m = 1 To modModelMap.MK_LAST + 1
        If m <= modModelMap.MK_ANCHOR Or m >= modModelMap.MK_SPILLED Then
            r = r + 1
            modModelMap.GetMarkerLook IIf(m > modModelMap.MK_LAST, modModelMap.MK_ERROR + 1, m), fill, ink, meaning
            PlainText ws.cells(r, 1), IIf(m > modModelMap.MK_LAST, t(modModelMap.MK_ERROR + 1), t(m))
            ws.cells(r, 1).Interior.Color = fill
            ws.cells(r, 1).Font.Color = ink
            ws.cells(r, 1).HorizontalAlignment = xlCenter
            ws.cells(r, 2).value = meaning
        End If
    Next m
    r = r + 2
    ws.cells(r, 1).value = "How to read it": ws.cells(r, 1).Font.bold = True
    For Each x In Array( _
        "Two formulas are the same when their R1C1 text is the same, which is what copying a formula produces.", _
        "Good practice looks like a few * at the left or top of large green areas. A dynamic array needs one # for its whole outlined range.", _
        "Orange cells come first: x is a formula that breaks a run, ! is a number typed over one. They are in the review list with the formula expected there.", _
        "Not called a break: an interruption that comes back along the line (quarter totals), a line of its own across the run (a subtotal row, a column of inputs), a SUM or SUBTOTAL inside a column of other formulas, and anything inside a run of fixed values such as =0.", _
        "An {array} formula entered in a single cell is treated as an ordinary formula.", _
        "Table references such as [@Jan] and [@Feb] differ in text, so a formula copied across table columns shows as new in each column.", _
        "Folded rows and columns are identical to the line before them. Use the + buttons, or the 2 in the corner, to open them. Row numbers and column letters are the model's own.")
        r = r + 1
        If withMaps Or Not (x Like "Folded*") Then ws.cells(r, 2).value = x
    Next x
    ws.Columns(1).ColumnWidth = 14: ws.Columns(2).ColumnWidth = 120
    ws.Columns(2).WrapText = True
    ws.Range("A1:A2").WrapText = False
    ws.UsedRange.VerticalAlignment = xlTop
End Sub

Private Sub WriteReview(ByVal ws As Worksheet, ByVal book As String)
    Dim rows As Variant, n As Long
    Title ws, "Review first", "Most serious first. An empty list means no breaks were found, not that the formulas are right."
    ws.Range("A4:H4").value = Array("Worksheet", "Cell", "Rank", "Finding", "In the cell", "Expected by the pattern", "Why", "Reviewer comment")
    MapHead ws.Range("A4:H4")
    modModelMap.GetReviewRows rows
    If IsArray(rows) Then
        n = UBound(rows, 1)
        AsText ws.Range("A5").Resize(n, 8), rows
        ws.Range("C5").Resize(n, 1).NumberFormat = "0"
        ws.Range("C5").Resize(n, 1).value = ws.Range("C5").Resize(n, 1).value
        ws.Range("A4").Resize(n + 1, 8).AutoFilter
    Else
        ws.Range("A5").value = "Nothing found."
    End If
    Widths ws, Array(24, 14, 7, 30, 50, 50, 60, 40)
    Tag ws, "L|" & book & "|7"
End Sub

' One line per distinct formula. Reading these is reading the whole model.
Private Sub WriteChecklist(ByVal ws As Worksheet, ByVal book As String)
    Dim rows As Variant, n As Long
    Title ws, "Checklist", "One line per distinct formula, in reading order. Choose Yes under Reviewed as you go."
    ws.Range("A5:I5").value = Array("Worksheet", "First cell", "Kind", "Formula", "Cells", "Blocks", "Largest block", "Reviewed", "Comment")
    MapHead ws.Range("A5:I5")
    modModelMap.GetFormulaRows rows
    If IsArray(rows) Then
        n = UBound(rows, 1)
        AsText ws.Range("A6").Resize(n, 9), rows
        ws.Range("E6").Resize(n, 2).NumberFormat = "#,##0"
        ws.Range("E6").Resize(n, 2).value = ws.Range("E6").Resize(n, 2).value
        ws.Range("H6").Resize(n, 2).NumberFormat = "General"
        ws.Range("H6").Resize(n, 1).Validation.Add xlValidateList, xlValidAlertStop, , "Yes,No"
        ws.Range("A3").Formula = "=""Reviewed: ""&COUNTIF(H6:H" & n + 5 & ",""Yes"")&"" of " & n & " formulas (""&TEXT(COUNTIF(H6:H" & n + 5 & _
            ",""Yes"")/" & n & ",""0%"")&""), covering ""&TEXT(SUMIF(H6:H" & n + 5 & ",""Yes"",E6:E" & n + 5 & ")/SUM(E6:E" & n + 5 & "),""0%"")&"" of formula cells."""
        ws.Range("A3").Font.bold = True
        ws.Range("A5").Resize(n + 1, 9).AutoFilter
    Else
        ws.Range("A6").value = "No formulas."
    End If
    Widths ws, Array(24, 12, 22, 90, 10, 10, 18, 11, 50)
    Tag ws, "L|" & book & "|7"
End Sub

Private Sub WriteBlocks(ByVal ws As Worksheet, ByVal book As String)
    Dim rows As Variant, n As Long, total As Long
    Title ws, "Blocks", "Rectangles of cells holding the same formula, and the ranges dynamic arrays fill."
    ws.Range("A4:H4").value = Array("Worksheet", "Cells", "Kind", "Formula cells", "All cells", "Rows", "Columns", "Formula in the first cell")
    MapHead ws.Range("A4:H4")
    modModelMap.GetBlockRows MAX_BLOCK_ROWS, rows, total
    If IsArray(rows) Then
        n = UBound(rows, 1)
        AsText ws.Range("A5").Resize(n, 8), rows
        ws.Range("D5").Resize(n, 4).NumberFormat = "#,##0"
        ws.Range("D5").Resize(n, 4).value = ws.Range("D5").Resize(n, 4).value
        ws.Range("A4").Resize(n + 1, 8).AutoFilter
        If total > n Then
            ws.Range("A2").value = "LIST CUT: " & Format$(total, "#,##0") & " blocks; the first " & Format$(n, "#,##0") & " are listed."
            ws.Range("A2").Font.bold = True
        End If
    Else
        ws.Range("A5").value = "No formulas."
    End If
    Widths ws, Array(24, 18, 22, 13, 13, 9, 9, 90)
    Tag ws, "L|" & book & "|8"
End Sub

Private Sub WriteMapChecks(ByVal ws As Worksheet)
    Dim a As Variant, i As Long
    a = modModelMap.MapChecks()
    Title ws, "Tie-out checks", ""
    ws.Range("A3:E3").value = Array("Check", "Left side", "Right side", "Difference", "Result")
    MapHead ws.Range("A3:E3")
    For i = 1 To 6
        ws.cells(3 + i, 1).value = a(i, 1)
        ws.cells(3 + i, 2).value = a(i, 2)
        ws.cells(3 + i, 3).value = a(i, 3)
        ws.cells(3 + i, 4).FormulaR1C1 = "=RC[-2]-RC[-1]"
        ws.cells(3 + i, 5).FormulaR1C1 = "=IF(RC[-1]=0,""OK"",""CHECK"")"
    Next i
    ws.Range("B4:D9").NumberFormat = "#,##0"
    Widths ws, Array(74, 13, 13, 13, 10)
End Sub

' ----------------------------------------------------------------------------
'  Double-click: from the map or a list to the cell in the model
' ----------------------------------------------------------------------------
' Called for every double-click in every workbook, so it leaves at once unless the sheet has the label.
Public Sub GoToModel(ByVal sh As Object, ByVal target As Range, ByRef Cancel As Boolean)
    Dim i As Long, s As String, parts() As String, sheetName As String, addr As String, wb As Workbook, ws As Worksheet
    On Error GoTo Quiet
    If Not TypeOf sh Is Worksheet Then Exit Sub
    For i = 1 To sh.CustomProperties.count
        If sh.CustomProperties(i).name = TAG_NAME Then s = CStr(sh.CustomProperties(i).value)
    Next i
    If Len(s) = 0 Then Exit Sub
    parts = Split(s, "|", 3)
    If parts(0) = "M" Then
        sheetName = parts(2): addr = target.cells(1, 1).Address
    Else
        If target.Column > CLng(parts(2)) Then Exit Sub         ' Reviewed and Comment are for typing in
        If target.row < 5 Then Exit Sub
        sheetName = CStr(sh.cells(target.row, 1).value): addr = CStr(sh.cells(target.row, 2).value)
        If Len(addr) = 0 Or addr = "First cell" Then Exit Sub
    End If
    Cancel = True
    On Error Resume Next
    Set wb = Workbooks(parts(1))
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo Quiet
    If wb Is Nothing Then
        MsgBox "To go to the cell, please open " & parts(1) & " first, then double-click again.", vbInformation, "Model Map"
    ElseIf ws Is Nothing Then
        MsgBox "The sheet " & sheetName & " is no longer in " & parts(1) & ".", vbInformation, "Model Map"
    ElseIf ws.visible <> xlSheetVisible Then
        MsgBox sheetName & " is a hidden sheet. Unhide it to go to " & Replace(addr, "$", "") & ".", vbInformation, "Model Map"
    Else
        Application.Goto ws.Range(addr), False
    End If
Quiet:
End Sub

' ----------------------------------------------------------------------------
'  Helpers
' ----------------------------------------------------------------------------
Private Sub Title(ByVal ws As Worksheet, ByVal heading As String, ByVal note As String)
    ws.Range("A1").value = heading
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.bold = True
    If Len(note) > 0 Then PlainText ws.Range("A2"), note
End Sub

Private Sub PlainText(ByVal c As Range, ByVal s As String)
    c.NumberFormat = "@"
    c.value = s
End Sub

Private Sub AsText(ByVal area As Range, ByRef rows As Variant)
    area.NumberFormat = "@"                            ' BEFORE the values: text stays text
    area.value = rows
    area.VerticalAlignment = xlTop
End Sub

Private Sub MapHead(ByVal r As Range)
    r.Font.bold = True
    r.Font.Color = vbWhite
    r.Interior.Color = MAP_HEAD
End Sub

Private Sub Widths(ByVal ws As Worksheet, ByVal w As Variant)
    Dim i As Long
    For i = 0 To UBound(w)
        ws.Columns(i + 1).ColumnWidth = w(i)
    Next i
End Sub

Private Sub PrintWide(ByVal ws As Worksheet)
    On Error Resume Next                               ' no printer installed: printing setup is not essential
    Application.PrintCommunication = False             ' send the settings together: each one alone is slow
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    Application.PrintCommunication = True
End Sub
