Attribute VB_Name = "modReconcile"
Option Explicit
Option Private Module

' ============================================================================
'  modReconcile
'  Reconcile Two Lists: adds up the amounts per key in each list and compares the
'  totals. This module reads and matches; modReconcileReport writes the result to a
'  new workbook; frmReconcile asks what to compare. The lists are never changed.
'
'  RULES
'   - The first row of each range is its headers.
'   - A key may appear several times: the amounts are added up first, then compared.
'   - The number 123 and the text "123" are the same key. "00123" and "123" are the
'     same only when the user ticks that option.
'   - A row with no key, or whose amount is not a number, is never dropped silently:
'     it is listed on the Left Out sheet. Rows that are empty in all chosen columns
'     are not counted as rows.
'   - Amounts are added as Decimals, so 0.1 + 0.2 - 0.3 is exactly 0.
' ============================================================================

Public Const RECON_TITLE As String = "Reconcile Two Lists"
Public Const RECON_MAX_ROWS As Long = 500000           ' per list; the report needs room for them

' One row of results per key. Index 1 = list A, 2 = list B.
Private mDict As Object
Private mN As Long
Private mKey() As Variant                              ' (1 To 2, 1 To n) the key as first seen
Private mSum() As Variant                              ' (1 To 2, 1 To n) Decimal
Private mRows() As Long                                ' (1 To 2, 1 To n) source rows
Private mFirst() As Long                               ' (1 To 2, 1 To n) first source row on the sheet
Private mLeft As Collection                            ' Array(list, row, key1, key2, what the amount cell holds, number or Empty, reason)
Private mSrcRows(1 To 2) As Long
Private mSrcTotal(1 To 2) As Variant                   ' added up by Excel, not by this module
Private mHidden(1 To 2) As Long
Private mSrcText(1 To 2) As String
Private mHead(1 To 2, 1 To 3) As String                ' headers: key, second key, amount
Private mFormat(1 To 3) As String                      ' number formats of list A's columns
Private mTol As Variant
Private mFlipB As Boolean
Private mLoose As Boolean
Private mZeros As Boolean
Private mTwoKeys As Boolean

Public Sub UI_ReconcileLists()
    Dim f As frmReconcile, r As Range, side As Long, why As String, done As Boolean
    If ActiveWorkbook Is Nothing Then
        MsgBox "Please open a workbook first.", vbInformation, RECON_TITLE
        Exit Sub
    End If
    Set f = New frmReconcile
    If TypeName(Application.Selection) = "Range" Then
        For side = 1 To Application.Selection.Areas.count
            If side <= 2 Then
                Set r = WholeList(Application.Selection.Areas(side))
                If r.rows.count > 1 And r.Columns.count > 1 Then f.SetList side, r
            End If
        Next side
    End If
    modModernUI.CenterOnExcel f
    Do
        f.Show vbModal
        Select Case f.Action
            Case "pick1", "pick2"
                side = CLng(Right$(f.Action, 1))
                Set r = PickList(side)
                If Not r Is Nothing Then f.SetList side, r
            Case "compare"
                On Error Resume Next
                Err.Clear
                Application.cursor = xlWait
                why = ReconcileLists(f.ListRange(1), f.KeyColumn(1), f.SecondKey(1), f.AmountColumn(1), _
                                     f.ListRange(2), f.KeyColumn(2), f.SecondKey(2), f.AmountColumn(2), _
                                     f.Tolerance, f.FlipB, f.Loose, f.DropZeros)
                If Err.Number <> 0 Then why = "The lists could not be read: " & Err.description
                Err.Clear
                If Len(why) = 0 Then
                    modReconcileReport.ExportReconciliation
                    If Err.Number <> 0 Then why = "The report could not be written: " & Err.description
                End If
                Application.cursor = xlDefault
                On Error GoTo 0
                ReleaseReconciliation
                If Len(why) = 0 Then done = True Else f.Say why
            Case Else
                done = True
        End Select
    Loop Until done
    Unload f
End Sub

Private Function PickList(ByVal side As Long) As Range
    Dim r As Range
    On Error Resume Next
    Set r = Application.InputBox("Select list " & Chr$(64 + side) & ", with its header row." & vbCrLf & _
                                 "One cell inside it is enough when it has no empty rows or columns." & vbCrLf & _
                                 "It may be on another sheet or in another open workbook.", RECON_TITLE, Type:=8)
    On Error GoTo 0
    If Not r Is Nothing Then Set PickList = WholeList(r.Areas(1))
End Function

' One cell stands for the table or block around it. Whole columns are cut to the used part of the sheet.
Public Function WholeList(ByVal r As Range) As Range
    Dim lo As ListObject, x As Range
    Set WholeList = r
    If r.CountLarge = 1 Then
        Set lo = r.ListObject
        If lo Is Nothing Then
            Set WholeList = r.CurrentRegion
        Else
            Set WholeList = lo.Range
            If lo.ShowTotals Then Set WholeList = lo.Range.Resize(lo.Range.rows.count - 1)
        End If
    Else
        Set x = Intersect(r, r.Worksheet.UsedRange)
        If Not x Is Nothing Then Set WholeList = x
    End If
End Function

Public Sub ReleaseReconciliation()
    Set mDict = Nothing
    Set mLeft = Nothing
    Erase mKey, mSum, mRows, mFirst
    mN = 0
End Sub

' ----------------------------------------------------------------------------
'  Matching. Column numbers count within each range; a second key of 0 means none.
'  Returns "" or what is wrong.
' ----------------------------------------------------------------------------
Public Function ReconcileLists(ByVal a As Range, ByVal aKey As Long, ByVal aKey2 As Long, ByVal aAmt As Long, _
                               ByVal b As Range, ByVal bKey As Long, ByVal bKey2 As Long, ByVal bAmt As Long, _
                               ByVal tol As Double, ByVal flipB As Boolean, ByVal loose As Boolean, _
                               ByVal dropZeros As Boolean) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim side As Long
    If a Is Nothing Then ReconcileLists = "Choose list A.": Exit Function
    If b Is Nothing Then ReconcileLists = "Choose list B.": Exit Function
    If a.rows.count < 2 Or b.rows.count < 2 Then ReconcileLists = "Each list needs a header row and at least one row below it.": Exit Function
    If a.rows.count > RECON_MAX_ROWS Or b.rows.count > RECON_MAX_ROWS Then
        ReconcileLists = "A list can have at most " & Format$(RECON_MAX_ROWS, "#,##0") & " rows."
        Exit Function
    End If
    If aKey = 0 Or bKey = 0 Or aAmt = 0 Or bAmt = 0 Then ReconcileLists = "Choose a key column and an amount column for both lists.": Exit Function
    If (aKey2 = 0) <> (bKey2 = 0) Then ReconcileLists = "Choose a second key for both lists, or for neither.": Exit Function
    If aAmt = aKey Or aAmt = aKey2 Or bAmt = bKey Or bAmt = bKey2 Then ReconcileLists = "The amount column cannot also be a key.": Exit Function
    If aKey = aKey2 Or bKey = bKey2 Then ReconcileLists = "The two keys of a list must be different columns.": Exit Function
    If tol < 0 Then ReconcileLists = "The tolerance cannot be negative.": Exit Function

    Set mDict = CreateObject("Scripting.Dictionary")
    Set mLeft = New Collection
    mN = 0
    ReDim mKey(1 To 2, 1 To 1024): ReDim mSum(1 To 2, 1 To 1024): ReDim mRows(1 To 2, 1 To 1024): ReDim mFirst(1 To 2, 1 To 1024)
    mTol = CDec(tol): mFlipB = flipB: mLoose = loose: mZeros = dropZeros: mTwoKeys = (aKey2 > 0)
    mFormat(1) = a.cells(2, aKey).NumberFormat
    If mTwoKeys Then mFormat(2) = a.cells(2, aKey2).NumberFormat
    mFormat(3) = a.cells(2, aAmt).NumberFormat
    ReadList 1, a, aKey, aKey2, aAmt
    ReadList 2, b, bKey, bKey2, bAmt
    For side = 1 To 2
        If mSrcRows(side) = 0 Then ReconcileLists = "List " & Chr$(64 + side) & " holds no rows below its headers."
    Next side
End Function

Private Sub ReadList(ByVal side As Long, ByVal rg As Range, ByVal cKey As Long, ByVal cKey2 As Long, ByVal cAmt As Long)
    Dim body As Range, k1 As Variant, k2 As Variant, v As Variant, i As Long, n As Long, id As Long
    Dim s As String, x As Variant, why As String, num As Variant, top As Long
    n = rg.rows.count - 1
    Set body = rg.Offset(1, 0).Resize(n)
    top = body.Row - 1
    k1 = modXLEdgeHelpers.CellGrid(body.Columns(cKey).Value2)
    If cKey2 > 0 Then k2 = modXLEdgeHelpers.CellGrid(body.Columns(cKey2).Value2)
    v = modXLEdgeHelpers.CellGrid(body.Columns(cAmt).Value2)
    mSrcText(side) = "[" & rg.Worksheet.Parent.name & "]" & rg.Worksheet.name & "!" & rg.Address(False, False)
    mHead(side, 1) = HeadText(rg, cKey)
    mHead(side, 2) = IIf(cKey2 > 0, HeadText(rg, IIf(cKey2 > 0, cKey2, 1)), "")
    mHead(side, 3) = HeadText(rg, cAmt)
    mHidden(side) = HiddenRows(body)
    mSrcRows(side) = 0
    ' Excel's own total of the column, to check this module's arithmetic against. 9 = SUM, 6 = skip error values.
    mSrcTotal(side) = Application.WorksheetFunction.Aggregate(9, 6, body.Columns(cAmt))

    For i = 1 To n
        x = Empty
        If cKey2 > 0 Then x = k2(i, 1)
        If Len(CellText(k1(i, 1))) > 0 Or Len(CellText(x)) > 0 Or Len(CellText(v(i, 1))) > 0 Then
            mSrcRows(side) = mSrcRows(side) + 1
            why = "": num = Empty
            If VarType(v(i, 1)) = vbDouble Then num = v(i, 1)
            If IsError(k1(i, 1)) Or IsError(x) Then
                why = "The key is an error value"
            ElseIf Len(Trim$(CellText(k1(i, 1)))) = 0 And Len(Trim$(CellText(x))) = 0 Then
                why = "The key is blank"
            ElseIf IsError(v(i, 1)) Then
                why = "The amount is an error value"
            ElseIf Len(CellText(v(i, 1))) = 0 Then
                why = "The amount is blank"
            ElseIf VarType(v(i, 1)) = vbString Then
                why = IIf(IsNumeric(v(i, 1)), "The amount is a number stored as text", "The amount is text")
            ElseIf IsEmpty(num) Then
                why = "The amount is not a number"
            ElseIf Abs(num) > 1E+20 Then
                why = "The amount is too large to add exactly"
            End If
            If Len(why) > 0 Then
                mLeft.Add Array(side, top + i, k1(i, 1), x, CellText(v(i, 1)), num, why)
            Else
                s = KeyText(k1(i, 1))
                If cKey2 > 0 Then s = s & Chr$(31) & KeyText(x)
                If mDict.Exists(s) Then
                    id = mDict(s)
                Else
                    id = NewKey(s, k1(i, 1), x)
                End If
                mSum(side, id) = mSum(side, id) + CDec(num)
                mRows(side, id) = mRows(side, id) + 1
                If mFirst(side, id) = 0 Then mFirst(side, id) = top + i
            End If
        End If
    Next i
End Sub

Private Function HeadText(ByVal rg As Range, ByVal c As Long) As String
    HeadText = Trim$(CellText(rg.cells(1, c).Value2))
    If Len(HeadText) = 0 Then HeadText = "Column " & c
End Function

Private Function NewKey(ByVal s As String, ByVal k1 As Variant, ByVal k2 As Variant) As Long
    mN = mN + 1
    If mN > UBound(mRows, 2) Then
        ReDim Preserve mKey(1 To 2, 1 To 2 * mN): ReDim Preserve mSum(1 To 2, 1 To 2 * mN)
        ReDim Preserve mRows(1 To 2, 1 To 2 * mN): ReDim Preserve mFirst(1 To 2, 1 To 2 * mN)
    End If
    mDict.Add s, mN
    mKey(1, mN) = k1: mKey(2, mN) = k2
    mSum(1, mN) = CDec(0): mSum(2, mN) = CDec(0)
    NewKey = mN
End Function

Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Then
        CellText = ErrorName(v)
    ElseIf Not IsEmpty(v) Then
        CellText = CStr(v)
    End If
End Function

Private Function ErrorName(ByVal v As Variant) As String
    Select Case CLng(v)
        Case 2000: ErrorName = "#NULL!"
        Case 2007: ErrorName = "#DIV/0!"
        Case 2015: ErrorName = "#VALUE!"
        Case 2023: ErrorName = "#REF!"
        Case 2029: ErrorName = "#NAME?"
        Case 2036: ErrorName = "#NUM!"
        Case 2042: ErrorName = "#N/A"
        Case Else: ErrorName = "#ERROR"
    End Select
End Function

' The key as it is compared. Value2 makes a date a number, so dates match whatever their format.
Private Function KeyText(ByVal v As Variant) As String
    Dim s As String
    s = CellText(v)
    If mLoose Then
        s = Trim$(Replace(Replace(Replace(s, ChrW$(160), " "), vbLf, " "), vbTab, " "))
        Do While InStr(s, "  ") > 0
            s = Replace(s, "  ", " ")
        Loop
        s = UCase$(s)
    End If
    If mZeros Then
        Do While s Like "0#*"
            s = Mid$(s, 2)
        Loop
    End If
    KeyText = s
End Function

' Hidden and filtered rows are included; the Summary says how many there were.
Private Function HiddenRows(ByVal body As Range) As Long
    Dim c As Long, ws As Worksheet, seen As Range
    Set ws = body.Worksheet
    For c = 1 To ws.Columns.count                     ' a column that is itself visible
        If Not ws.Columns(c).Hidden Then Exit For
    Next c
    If c > ws.Columns.count Then Exit Function
    Set seen = modXLEdgeHelpers.CellsOfType(ws.Range(ws.cells(body.Row, c), ws.cells(body.Row + body.rows.count - 1, c)), xlCellTypeVisible)
    HiddenRows = body.rows.count
    If Not seen Is Nothing Then HiddenRows = body.rows.count - CLng(seen.CountLarge)
End Function

' ----------------------------------------------------------------------------
'  For the report
' ----------------------------------------------------------------------------
Public Function ReconKeys() As Long
    ReconKeys = mN
End Function

' 1 matched, 2 amount differs, 3 only in A, 4 only in B
Public Function ReconKind(ByVal id As Long) As Long
    If mRows(2, id) = 0 Then
        ReconKind = 3
    ElseIf mRows(1, id) = 0 Then
        ReconKind = 4
    Else
        ReconKind = IIf(Abs(ReconAmount(1, id) - ReconAmount(2, id)) > mTol, 2, 1)
    End If
End Function

' As compared: list B's sign is already reversed when the user asked for that.
Public Function ReconAmount(ByVal side As Long, ByVal id As Long) As Variant
    ReconAmount = mSum(side, id)
    If side = 2 And mFlipB Then ReconAmount = -ReconAmount
End Function

Public Sub GetReconKey(ByVal id As Long, ByRef k1 As Variant, ByRef k2 As Variant, ByRef rowsA As Long, ByRef rowsB As Long, _
                       ByRef firstA As Long, ByRef firstB As Long)
    k1 = mKey(1, id): k2 = mKey(2, id)
    rowsA = mRows(1, id): rowsB = mRows(2, id)
    firstA = mFirst(1, id): firstB = mFirst(2, id)
End Sub

Public Sub GetReconSource(ByVal side As Long, ByRef where As String, ByRef rows As Long, ByRef total As Double, ByRef hiddenRows As Long)
    where = mSrcText(side): rows = mSrcRows(side): hiddenRows = mHidden(side)
    total = mSrcTotal(side)
    If side = 2 And mFlipB Then total = -total
End Sub

Public Function ReconHead(ByVal side As Long, ByVal col As Long) As String
    ReconHead = mHead(side, col)
End Function

Public Function ReconFormat(ByVal col As Long) As String
    ReconFormat = mFormat(col)
End Function

Public Function ReconLeftOut() As Collection
    Set ReconLeftOut = mLeft
End Function

Public Sub GetReconOptions(ByRef tol As Double, ByRef flipB As Boolean, ByRef loose As Boolean, ByRef dropZeros As Boolean, ByRef twoKeys As Boolean)
    tol = CDbl(mTol): flipB = mFlipB: loose = mLoose: dropZeros = mZeros: twoKeys = mTwoKeys
End Sub
