Attribute VB_Name = "modModelMapPaint"
Option Explicit
Option Private Module

' ============================================================================
'  modModelMapPaint
'  Paints the Model Map over the model itself, and takes it off again.
'
'  It never touches a cell's own color, number format or contents. The colors are
'  conditional formats placed on top, and each one carries a tag in its formula,
'      =N("XLEdgeMap")=0       (N of any text is 0, so this is always TRUE)
'  which is how Remove finds exactly these and leaves the model's own rules alone.
'
'  Painting still changes the file, and Ctrl+Z does not undo a macro, so the user is
'  asked first and advised to work read-only or on a copy.
' ============================================================================

Private Const PAINT_TAG As String = "XLEdgeMap"
Private Const AREAS_PER_RULE As Long = 40
Private Const MAX_PIECES As Long = 6000                 ' a sheet in more pieces than this is not painted

'#TEST-HOOKS-BEGIN  (removed from release builds)
Private mTestAnswer As Long                             ' 1 = yes, 2 = no
Public Sub TestHook_PaintAnswer(ByVal answer As Long)
    mTestAnswer = answer
End Sub
'#TEST-HOOKS-END

' Asks first, unless the workbook is open read-only. No is the default button.
Public Function OkToPaint(ByVal wb As Workbook) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function
    If wb.ReadOnly Then OkToPaint = True: Exit Function
'#TEST-HOOKS-BEGIN  (removed from release builds)
    If mTestAnswer > 0 Then OkToPaint = (mTestAnswer = 1): Exit Function
'#TEST-HOOKS-END
    OkToPaint = modXLEdgeHelpers.ConfirmDestructive(PaintWarning(wb), "Model Map")
End Function

Public Function PaintWarning(ByVal wb As Workbook) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim s As String
    s = "This paints the map over " & wb.name & "." & vbLf & vbLf & _
        "Recommended: open the model read-only, or work on a copy. This workbook is open for editing." & vbLf & vbLf & _
        "Values, formulas and the model's own formatting stay as they are, and Remove painted map takes the colors off. " & _
        "But Ctrl+Z cannot undo the painting, or anything done before it, and the colors are saved if you save the workbook."
    If AutoSaveIsOn(wb) Then
        s = s & vbLf & vbLf & "AUTOSAVE IS ON: the colors will be saved at once, and everyone sharing this file will see them."
    End If
    PaintWarning = s & vbLf & vbLf & "Paint this workbook anyway?"
End Function

Private Function AutoSaveIsOn(ByVal wb As Object) As Boolean    ' late bound: older Excel has no such property
    On Error Resume Next
    AutoSaveIsOn = wb.AutoSaveOn
End Function

' Paints every mapped sheet. skipped: the sheets that could not be painted, and why. Returns how many were.
Public Function PaintMap(ByVal wb As Workbook, ByVal showMarkers As Boolean, ByRef skipped As String) As Long
    If modXLEdgeHelpers.FromCell() Or Not modModelMap.MapReady() Then Exit Function
    Dim k As Long, sheets As Long, book As String, name As String, mapped As Boolean
    Dim r0 As Long, c0 As Long, nr As Long, nc As Long, screenWas As Boolean, errNum As Long, errTxt As String
    modModelMap.GetMapBook book, sheets
    If book <> wb.name Then Exit Function
    screenWas = Application.ScreenUpdating
    On Error GoTo CleanExit
    Application.ScreenUpdating = False
    skipped = ""
    For k = 1 To sheets
        modModelMap.GetMapSheet k, name, mapped, r0, c0, nr, nc
        If mapped And nr > 0 Then
            If wb.Worksheets(name).ProtectContents Then
                skipped = skipped & IIf(Len(skipped) > 0, ", ", "") & name & " (protected)"
            ElseIf PaintSheet(wb.Worksheets(name), k, r0, c0, nr, nc, showMarkers) Then
                PaintMap = PaintMap + 1
            Else
                skipped = skipped & IIf(Len(skipped) > 0, ", ", "") & name & " (too many separate pieces; use a new workbook)"
            End If
        End If
    Next k
CleanExit:
    errNum = Err.Number: errTxt = Err.description
    Application.ScreenUpdating = screenWas
    If errNum <> 0 Then Err.Raise vbObjectError + 516, "Model Map", errTxt
End Function

Private Function PaintSheet(ByVal ws As Worksheet, ByVal k As Long, ByVal r0 As Long, ByVal c0 As Long, _
                            ByVal nr As Long, ByVal nc As Long, ByVal showMarkers As Boolean) As Boolean
    Dim code() As Byte, taken() As Boolean, look(0 To 63) As Long, a() As Long, n As Long, i As Long, j As Long, w As Long, h As Long
    Dim x As Long, y As Long, m As Long, fill As Long, ink As Long, meaning As String, t() As String, group As Long
    Dim area As Range, inArea As Long
    modModelMap.GetMapCodes k, code
    modModelMap.GetMarkerTexts t
    ' Cells painted alike share a number: the first marker with that color, or the marker itself when it is shown.
    For m = 1 To 63
        look(m) = m
        If Not showMarkers Then
            modModelMap.GetMarkerLook m, fill, ink, meaning
            For x = 1 To m
                modModelMap.GetMarkerLook x, y, ink, meaning
                If y = fill Then look(m) = x: Exit For
            Next x
        End If
    Next m
    look(0) = 0
    ReDim taken(1 To nr, 1 To nc)
    ReDim a(1 To 5, 1 To 256)
    For i = 1 To nr
        For j = 1 To nc
            If code(i, j) > 0 And Not taken(i, j) Then
                group = look(code(i, j))
                w = 1
                Do While j + w <= nc
                    If look(code(i, j + w)) <> group Or taken(i, j + w) Then Exit Do
                    w = w + 1
                Loop
                h = 1
                Do While i + h <= nr
                    For y = j To j + w - 1
                        If look(code(i + h, y)) <> group Or taken(i + h, y) Then Exit Do
                    Next y
                    h = h + 1
                Loop
                For x = i To i + h - 1
                    For y = j To j + w - 1
                        taken(x, y) = True
                    Next y
                Next x
                n = n + 1
                If n > MAX_PIECES Then Exit Function
                If n > UBound(a, 2) Then ReDim Preserve a(1 To 5, 1 To n * 2)
                a(1, n) = group: a(2, n) = r0 + i - 1: a(3, n) = c0 + j - 1: a(4, n) = h: a(5, n) = w
            End If
        Next j
    Next i
    RemoveFromSheet ws
    For group = 1 To 63
        Set area = Nothing: inArea = 0
        For x = 1 To n
            If a(1, x) = group Then
                If area Is Nothing Then
                    Set area = ws.cells(a(2, x), a(3, x)).Resize(a(4, x), a(5, x))
                Else
                    Set area = Union(area, ws.cells(a(2, x), a(3, x)).Resize(a(4, x), a(5, x)))
                End If
                inArea = inArea + 1
                If inArea = AREAS_PER_RULE Then PaintArea area, group, t(group), showMarkers: Set area = Nothing: inArea = 0
            End If
        Next x
        If Not area Is Nothing Then PaintArea area, group, t(group), showMarkers
    Next group
    PaintSheet = True
End Function

Private Sub PaintArea(ByVal area As Range, ByVal m As Long, ByVal marker As String, ByVal showMarkers As Boolean)
    Dim fc As FormatCondition, fill As Long, ink As Long, meaning As String, q As String
    modModelMap.GetMarkerLook m, fill, ink, meaning
    Set fc = area.FormatConditions.Add(xlExpression, , "=N(""" & PAINT_TAG & """)=0")
    fc.Interior.Color = fill
    fc.Font.Color = ink
    ' Shows the marker in place of the value. Only the display changes, and text cells keep their text.
    If showMarkers And (m And (modModelMap.MK_ERROR - 1)) <> modModelMap.MK_TEXT Then
        q = """" & marker & """"
        fc.NumberFormat = q & ";" & q & ";" & q & ";" & q
    End If
    fc.StopIfTrue = True
    fc.SetFirstPriority
End Sub

' Takes the paint off every sheet of the workbook. skipped: protected sheets that still have some.
Public Function RemovePaint(ByVal wb As Workbook, ByRef skipped As String) As Long
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim ws As Worksheet, screenWas As Boolean
    screenWas = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo CleanExit
    skipped = ""
    For Each ws In wb.Worksheets
        If PaintRules(ws) > 0 Then
            If ws.ProtectContents Then
                skipped = skipped & IIf(Len(skipped) > 0, ", ", "") & ws.name
            Else
                RemoveFromSheet ws
                RemovePaint = RemovePaint + 1
            End If
        End If
    Next ws
CleanExit:
    Application.ScreenUpdating = screenWas
    If Err.Number <> 0 Then Err.Raise vbObjectError + 516, "Model Map", Err.description
End Function

Private Function PaintRules(ByVal ws As Worksheet) As Long
    Dim i As Long
    For i = 1 To ws.cells.FormatConditions.count
        If IsPaint(ws.cells.FormatConditions(i)) Then PaintRules = PaintRules + 1
    Next i
End Function

Private Sub RemoveFromSheet(ByVal ws As Worksheet)
    Dim i As Long
    For i = ws.cells.FormatConditions.count To 1 Step -1
        If IsPaint(ws.cells.FormatConditions(i)) Then ws.cells.FormatConditions(i).Delete
    Next i
End Sub

' fc can also be a color scale, data bar or icon set, which have no Formula1.
Private Function IsPaint(ByVal fc As Object) As Boolean
    If fc.Type <> xlExpression Then Exit Function
    IsPaint = (InStr(1, fc.Formula1, """" & PAINT_TAG & """", vbBinaryCompare) > 0)
End Function
