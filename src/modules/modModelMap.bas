Attribute VB_Name = "modModelMap"
Option Explicit
Option Private Module

' ============================================================================
'  modModelMap
'  Model Map: shows, cell by cell, which formulas are copies of their neighbors
'  and which have to be read. This module works the map out; modModelMapReport
'  writes it to a new workbook and modModelMapPaint paints it over the model.
'
'  THE IDEA. In R1C1 form a formula copied down or across has the same text in
'  every cell: =A1*2 in B1 and =A2*2 in B2 are both =RC[-1]*2. So "same text"
'  means "same formula", and comparing each cell with the one above and the one to
'  the left tells a copy from something new. Workbook Analysis already gives every
'  different text a number, so here it is only numbers that are compared.
'
'  WORDS USED
'   distinct formula  one R1C1 text on one sheet, however many cells hold it
'   block             a rectangle of cells holding the same formula
'   break             1 to 3 cells that differ inside a run of matching formulas
'   filled cell       a result of a dynamic array (or old array) in another cell
'
'  It only reads. Nothing in the model is changed.
' ============================================================================

' ---- markers: every occupied cell gets exactly one, so they can be tied out
Public Const MK_NEW As Long = 1
Public Const MK_LEFT As Long = 2
Public Const MK_ABOVE As Long = 3
Public Const MK_BOTH As Long = 4
Public Const MK_REPEAT As Long = 5
Public Const MK_BREAK As Long = 6
Public Const MK_OVER As Long = 7
Public Const MK_ANCHOR As Long = 8                  ' +1 copy of left, +2 of above, +3 of both
Public Const MK_SPILLED As Long = 12
Public Const MK_OLDARRAY As Long = 13
Public Const MK_OLDFILL As Long = 14
Public Const MK_USED As Long = 15
Public Const MK_UNUSED As Long = 16
Public Const MK_PIVOT As Long = 17
Public Const MK_TEXT As Long = 18
Public Const MK_OTHER As Long = 19
Public Const MK_LAST As Long = 19
Public Const MK_ERROR As Long = 32                  ' added to a marker when the cell shows an error

' ---- statistics, one set per sheet; sheet 0 = all mapped sheets
Public Const ST_FORMULAS As Long = 1
Public Const ST_DISTINCT As Long = 2
Public Const ST_BLOCKS As Long = 3
Public Const ST_SINGLE As Long = 4
Public Const ST_LARGEST As Long = 5
Public Const ST_INBLOCKS As Long = 6
Public Const ST_ROWS As Long = 7
Public Const ST_ROWSONE As Long = 8
Public Const ST_BREAKS As Long = 9
Public Const ST_OVER As Long = 10
Public Const ST_ERRORS As Long = 11
Public Const ST_ANCHORS As Long = 12
Public Const ST_SPILLED As Long = 13
Public Const ST_OLDARRAYS As Long = 14
Public Const ST_OLDFILL As Long = 15
Public Const ST_OCCUPIED As Long = 16
Public Const ST_COUNT As Long = 16

' ---- the reading. A guide only: the limits are printed in the report.
Public Const READ_MIN_CELLS As Long = 20            ' fewer calculated cells than this: no reading
Public Const READ_GOOD_SHARE As Double = 0.8        ' share of calculated cells in blocks of 2 or more
Public Const READ_ONEOFF_SHARE As Double = 0.5    ' under this: mostly formulas used once, which is not the same as inconsistent
Public Const READ_BAD_BREAKS As Double = 0.02       ' breaks and typed-over cells per formula ...
Public Const READ_BAD_COUNT As Long = 3             ' ... and at least this many

Public Const BLK_FORMULA As Long = 1
Public Const BLK_SPILL As Long = 2
Public Const BLK_OLD As Long = 3

Private Const MAX_GAP As Long = 3                   ' cells between two matching runs that still count as a break
Private Const SPILL_ERROR As Long = 2045            ' #SPILL!
Private Const IS_ERROR As Long = 10                 ' VarType of an error value

Private Type TGrid
    ws As Worksheet
    name As String
    mapped As Boolean
    r0 As Long: c0 As Long: nr As Long: nc As Long
    code() As Byte
    stat(1 To ST_COUNT) As Double
End Type

Private Type TBlock
    sheet As Long
    pat As Long
    what As Long
    r1 As Long: c1 As Long: r2 As Long: c2 As Long
    formulas As Double                              ' cells holding the formula
    cells As Double                                 ' all cells, filled ones included
End Type

Private Type TFormula
    sheet As Long
    r As Long: c As Long                            ' where it first appears
    what As Long
    cells As Double
    blocks As Long
    biggest As Long                                 ' its largest block
End Type

Private Type TReview
    rank As Long
    sheet As Long
    r1 As Long: c1 As Long: r2 As Long: c2 As Long
    what As String
    expected As String
    actual As String
    why As String
End Type

Private mG() As TGrid
Private mSheets As Long
Private mB() As TBlock
Private mBCount As Long
Private mF() As TFormula                            ' by formula number
Private mFCount As Long
Private mFirst() As Long                            ' formula numbers in order of appearance
Private mFirstCount As Long
Private mR() As TReview
Private mRCount As Long
Private mBookName As String
Private mDone As Boolean

' ---- the sheet being worked on
Private kind() As Byte
Private pat() As Long
Private usedBy() As Long
Private v As Variant
Private arr() As Byte                               ' 1 spill formula, 2 spilled, 3 old array formula, 4 filled by it
Private flag() As Byte                              ' 1 break, 2 typed over, 3 already listed
Private nr As Long
Private nc As Long
Private mCells() As Long                            ' for the line being checked, by formula number
Private mPlaces() As Long
Private mTyped() As Long

' ----------------------------------------------------------------------------
'  Entry points
' ----------------------------------------------------------------------------
Public Sub UI_ShowModelMap()
    If ActiveWorkbook Is Nothing Then
        MsgBox "Please open a workbook first.", vbInformation, "Model Map"
        Exit Sub
    End If
    ' One window at a time, for the active workbook.
    Dim f As frmModelMap, i As Long
    For i = VBA.UserForms.count - 1 To 0 Step -1
        If TypeOf VBA.UserForms(i) Is frmModelMap Then
            Set f = VBA.UserForms(i)
            If f.ForBook() = ActiveWorkbook.name Then f.Show vbModeless: Exit Sub
            Unload f
        End If
    Next i
    Set f = New frmModelMap
    modModernUI.CenterOnExcel f
    f.Show vbModeless
End Sub

' sheetNames: an array of worksheet names, or Empty for all of them. The whole workbook is read
' either way, so a number used only on another sheet is never called unused.
Public Sub BuildMap(ByVal wb As Workbook, ByVal sheetNames As Variant)
    Dim k As Long, notes As Collection, arrays As Long, x As Variant
    Dim ws As Worksheet, st As Long
    ReleaseMap
    modWorkbookAnalysis.Analyze wb
    mBookName = wb.name
    mSheets = wb.Worksheets.count
    ReDim mG(0 To mSheets)
    modWorkbookAnalysis.GetTotals mFCount, arrays, notes
    ReDim mF(0 To mFCount)
    ReDim mCells(0 To mFCount): ReDim mPlaces(0 To mFCount): ReDim mTyped(0 To mFCount)
    ReDim mFirst(0 To mFCount)
    ReDim mB(1 To 256)
    ReDim mR(1 To 256)
    mG(0).name = "All mapped sheets"
    For k = 1 To mSheets
        With mG(k)
            modWorkbookAnalysis.GetSheetArea k, ws, .r0, .c0, .nr, .nc
            Set .ws = ws
            .name = ws.name
            .mapped = Not IsArray(sheetNames)
            If IsArray(sheetNames) Then
                For Each x In sheetNames
                    If StrComp(CStr(x), .name, vbTextCompare) = 0 Then .mapped = True
                Next x
            End If
            modWorkbookAnalysis.SelectSheet k, .mapped
        End With
        If mG(k).mapped And mG(k).nr > 0 Then BuildSheet k, arrays
    Next k
    For k = 1 To mSheets
        For st = 1 To ST_COUNT
            If st = ST_LARGEST Then
                If mG(k).stat(st) > mG(0).stat(st) Then mG(0).stat(st) = mG(k).stat(st)
            Else
                mG(0).stat(st) = mG(0).stat(st) + mG(k).stat(st)
            End If
        Next st
    Next k
    SortReview
    FreeSheet
    mDone = True
End Sub

Public Sub ReleaseMap()
    Erase mG, mB, mF, mFirst, mR
    mSheets = 0: mBCount = 0: mFCount = 0: mFirstCount = 0: mRCount = 0
    FreeSheet
    mDone = False
    modWorkbookAnalysis.Release
End Sub

Private Sub FreeSheet()
    Erase kind, pat, usedBy, arr, flag, mCells, mPlaces, mTyped
    v = Empty
End Sub

' ----------------------------------------------------------------------------
'  One sheet
' ----------------------------------------------------------------------------
Private Sub BuildSheet(ByVal k As Long, ByVal arrays As Long)
    Dim pivot() As Boolean, i As Long, j As Long, pass As Long, lineP() As Long, lineK() As Long
    nr = mG(k).nr: nc = mG(k).nc
    modWorkbookAnalysis.GetSheetCells k, kind, pat, usedBy, v
    ReDim arr(1 To nr, 1 To nc)
    ReDim flag(1 To nr, 1 To nc)
    ReDim pivot(1 To nr, 1 To nc)
    ReDim mG(k).code(1 To nr, 1 To nc)
    ReadArrays k, arrays
    ReadPivots k, pivot
    ReDim lineP(1 To IIf(nr > nc, nr, nc))
    ReDim lineK(1 To IIf(nr > nc, nr, nc))
    For pass = 1 To 2                               ' all breaks first; then line ends that are not breaks
        For i = 1 To nr
            For j = 1 To nc
                lineP(j) = PlainPattern(i, j): lineK(j) = Content(i, j, pivot(i, j))
            Next j
            If pass = 1 Then FindBreaks k, lineP, lineK, nc, i, 0 Else FindLineEnds k, lineP, lineK, nc, i, 0
        Next i
        For j = 1 To nc
            For i = 1 To nr
                lineP(i) = PlainPattern(i, j): lineK(i) = Content(i, j, pivot(i, j))
            Next i
            If pass = 1 Then FindBreaks k, lineP, lineK, nr, 0, j Else FindLineEnds k, lineP, lineK, nr, 0, j
        Next j
    Next pass
    Mark k, pivot
    FindBlocks k
    ListErrors k
End Sub

Private Sub ReadArrays(ByVal k As Long, ByVal arrays As Long)
    Dim n As Long, sheet As Long, what As Long, r1 As Long, c1 As Long, r2 As Long, c2 As Long
    Dim i As Long, j As Long, i1 As Long, j1 As Long, i2 As Long, j2 As Long, fill As Byte
    For n = 1 To arrays
        modWorkbookAnalysis.GetArrayBlock n, sheet, what, r1, c1, r2, c2
        ' {=SUM(A1:A3*B1:B3)} in one cell is an ordinary formula for this purpose: it can be copied.
        If sheet = k And (r2 > r1 Or c2 > c1) Then
            i1 = r1 - mG(k).r0 + 1: j1 = c1 - mG(k).c0 + 1
            i2 = r2 - mG(k).r0 + 1: j2 = c2 - mG(k).c0 + 1
            If i2 > nr Then i2 = nr
            If j2 > nc Then j2 = nc
            fill = IIf(what = modWorkbookAnalysis.ARR_SPILL, 2, 4)
            For i = i1 To i2
                For j = j1 To j2
                    arr(i, j) = fill
                Next j
            Next i
            arr(i1, j1) = fill - 1
            AddBlock k, pat(i1, j1), IIf(fill = 2, BLK_SPILL, BLK_OLD), i1, j1, i2, j2, 1
        End If
    Next n
    ' #SPILL!: a dynamic array that something blocks. It fills nothing, but it is one.
    For i = 1 To nr
        For j = 1 To nc
            If VarType(v(i, j)) = IS_ERROR Then
                If kind(i, j) = modWorkbookAnalysis.K_FORMULA And arr(i, j) = 0 Then
                    If v(i, j) = CVErr(SPILL_ERROR) Then
                        arr(i, j) = 1
                        AddBlock k, pat(i, j), BLK_SPILL, i, j, i, j, 1
                    End If
                End If
            End If
        Next j
    Next i
End Sub

Private Sub ReadPivots(ByVal k As Long, ByRef pivot() As Boolean)
    Dim pt As PivotTable, a As Range, i As Long, j As Long, i1 As Long, j1 As Long
    On Error Resume Next                            ' a damaged PivotTable must not stop the map
    For Each pt In mG(k).ws.PivotTables
        Set a = Nothing
        Set a = pt.TableRange2
        If Not a Is Nothing Then
            For i1 = a.row To a.row + a.Rows.count - 1
                For j1 = a.Column To a.Column + a.Columns.count - 1
                    i = i1 - mG(k).r0 + 1: j = j1 - mG(k).c0 + 1
                    If i >= 1 And j >= 1 And i <= nr And j <= nc Then pivot(i, j) = True
                Next j1
            Next i1
        End If
    Next pt
End Sub

' The formula number of an ordinary formula cell; 0 for anything else, arrays included.
Private Function PlainPattern(ByVal i As Long, ByVal j As Long) As Long
    If kind(i, j) = modWorkbookAnalysis.K_FORMULA And arr(i, j) = 0 Then PlainPattern = pat(i, j)
End Function

' 1 ordinary formula, 2 typed number, 0 anything else
Private Function Content(ByVal i As Long, ByVal j As Long, ByVal inPivot As Boolean) As Long
    If kind(i, j) = modWorkbookAnalysis.K_FORMULA Then
        If arr(i, j) = 0 Then Content = 1
    ElseIf kind(i, j) = modWorkbookAnalysis.K_NUMBER And Not inPivot Then
        Content = 2
    End If
End Function

' ----------------------------------------------------------------------------
'  Breaks. One row (j0 = 0) or one column (i0 = 0) at a time: 1 to 3 cells that
'  differ, with the same formula on both sides. Things that look like a break and
'  are ordinary layout are left out:
'    - an interruption that comes back along the line (a total after every quarter,
'      or two formulas taking turns)
'    - typed numbers that are as much a part of the line as the formulas are
'    - a line of its own across the run (a subtotal row, a column of inputs)
'    - a SUM or SUBTOTAL inside a column of other formulas
'  Gaps can overlap: two quarter totals match each other, with three months between them.
'  Each odd cell is compared once, with the formula that is most common along the line.
' ----------------------------------------------------------------------------
Private Sub FindBreaks(ByVal k As Long, ByRef p() As Long, ByRef c() As Long, ByVal n As Long, _
                       ByVal i0 As Long, ByVal j0 As Long)
    Dim a As Long, d As Long, q As Long, gaps As Long, g As Long, x As Long, ok As Boolean
    Dim gAt() As Long, gLen() As Long, best() As Long, bestLen() As Long
    ReDim gAt(1 To 8): ReDim gLen(1 To 8)
    For a = 1 To n - 1
        If p(a) > 0 Then
            If p(a + 1) <> p(a) And Not IsFixedValue(p(a)) Then
                For d = 2 To MAX_GAP + 1
                    If a + d > n Then Exit For
                    If c(a + d - 1) = 0 Then Exit For
                    If p(a + d) = p(a) Then
                        gaps = gaps + 1
                        If gaps > UBound(gAt) Then ReDim Preserve gAt(1 To gaps * 2): ReDim Preserve gLen(1 To gaps * 2)
                        gAt(gaps) = a + 1: gLen(gaps) = d - 1
                        Exit For
                    End If
                Next d
            End If
        End If
    Next a
    If gaps = 0 Then Exit Sub
    ReDim best(1 To n): ReDim bestLen(1 To n)
    ' For each formula on this line: its cells, the separate places it stands, and the typed cells inside it.
    For a = 1 To n
        x = p(a)
        If x > 0 Then
            mCells(x) = mCells(x) + 1
            If a = 1 Then
                mPlaces(x) = 1
            ElseIf p(a - 1) <> x Then
                mPlaces(x) = mPlaces(x) + 1
            End If
        End If
    Next a
    For g = 1 To gaps
        x = p(gAt(g) - 1)
        For q = gAt(g) To gAt(g) + gLen(g) - 1
            If p(q) = 0 Then mTyped(x) = mTyped(x) + 1
        Next q
    Next g
    For g = 1 To gaps
        x = p(gAt(g) - 1)
        For q = gAt(g) To gAt(g) + gLen(g) - 1
            If p(q) > 0 Then
                ok = (mPlaces(p(q)) = 1 And mCells(x) > 2)
            Else
                ok = (mCells(x) >= 3 * mTyped(x))
                If Not ok And gAt(g) > 2 Then ok = (p(gAt(g) - 2) = x)          ' or a run of 2 beside it
                If Not ok And gAt(g) + gLen(g) < n Then ok = (p(gAt(g) + gLen(g) + 1) = x)
            End If
            If ok Then
                If best(q) = 0 Then
                    best(q) = x: bestLen(q) = gLen(g)
                ElseIf mCells(x) > mCells(best(q)) Or (mCells(x) = mCells(best(q)) And gLen(g) < bestLen(q)) Then
                    best(q) = x: bestLen(q) = gLen(g)
                End If
            End If
        Next q
    Next g
    For q = 1 To n
        If best(q) > 0 Then JudgeCell k, best(q), p(q), i0 + IIf(i0 = 0, q, 0), j0 + IIf(j0 = 0, q, 0), (j0 = 0)
    Next q
    For a = 1 To n
        If p(a) > 0 Then mCells(p(a)) = 0: mPlaces(p(a)) = 0: mTyped(p(a)) = 0
    Next a
End Sub

' One cell of a gap. expected: the formula on both sides. inRow: the run goes across.
Private Sub JudgeCell(ByVal k As Long, ByVal expected As Long, ByVal own As Long, ByVal i As Long, ByVal j As Long, ByVal inRow As Boolean)
    Dim length As Long, closed As Boolean, a As Long, b As Long, sides As String
    If flag(i, j) <> 0 Then Exit Sub
    CrossRun own, i, j, inRow, length, closed, a, b
    sides = IIf(inRow, "the cells left and right of it", "the cells above and below it")
    If own = 0 Then
        If length >= 3 And Not closed Then          ' a whole line of typed numbers: probably inputs
            If a = IIf(inRow, i, j) Then
                If inRow Then
                    AddReview 5, k, a, j, b, j, "Typed numbers in a formula area", ExpectedAt(k, expected, i, j), "typed numbers", _
                              "A column of typed numbers crosses rows of matching formulas. Fine if these are inputs or actuals."
                Else
                    AddReview 5, k, i, a, i, b, "Typed numbers in a formula area", ExpectedAt(k, expected, i, j), "typed numbers", _
                              "A row of typed numbers crosses columns of matching formulas. Fine if these are inputs or actuals."
                End If
            End If
            Exit Sub
        End If
        flag(i, j) = 2
        AddReview 1, k, i, j, i, j, "Number typed over a formula", ExpectedAt(k, expected, i, j), CStr(v(i, j)), "Typed over: " & sides & " hold a formula."
    Else
        If length >= 3 Or (length = 2 And Not closed) Then Exit Sub
        If IsTotal(own) And Not IsTotal(expected) Then Exit Sub
        flag(i, j) = 1
        AddReview 2, k, i, j, i, j, "Formula breaks the pattern", ExpectedAt(k, expected, i, j), ActualAt(k, i, j), _
                  Difference(expected, own) & " from " & sides & "."
    End If
End Sub

' The run through this cell in the OTHER direction: how long, where, and whether a formula stands at
' an end of it (a patch inside a model) or not (a line of its own).
Private Sub CrossRun(ByVal own As Long, ByVal i As Long, ByVal j As Long, ByVal down As Boolean, _
                     ByRef length As Long, ByRef closed As Boolean, ByRef a As Long, ByRef b As Long)
    Dim last As Long
    last = IIf(down, nr, nc)
    a = IIf(down, i, j): b = a
    Do While a > 1
        If Not SameKind(own, IIf(down, a - 1, i), IIf(down, j, a - 1)) Then Exit Do
        a = a - 1
    Loop
    Do While b < last
        If Not SameKind(own, IIf(down, b + 1, i), IIf(down, j, b + 1)) Then Exit Do
        b = b + 1
    Loop
    length = b - a + 1
    closed = False
    If a > 1 Then closed = (PlainPattern(IIf(down, a - 1, i), IIf(down, j, a - 1)) > 0)
    If b < last And Not closed Then closed = (PlainPattern(IIf(down, b + 1, i), IIf(down, j, b + 1)) > 0)
End Sub

Private Function SameKind(ByVal own As Long, ByVal i As Long, ByVal j As Long) As Boolean
    If own > 0 Then
        SameKind = (PlainPattern(i, j) = own)
    Else
        SameKind = (kind(i, j) = modWorkbookAnalysis.K_NUMBER)
    End If
End Function

' The last cell of a line differs from the three or more before it and matches nothing beside it.
Private Sub FindLineEnds(ByVal k As Long, ByRef p() As Long, ByRef c() As Long, ByVal n As Long, ByVal i0 As Long, ByVal j0 As Long)
    Dim a As Long
    For a = 3 To n - 1
        If p(a) > 0 And p(a + 1) > 0 And p(a + 1) <> p(a) Then LineEnd k, p, c, n, a, i0, j0
    Next a
End Sub

' a: the last cell of the run.
Private Sub LineEnd(ByVal k As Long, ByRef p() As Long, ByRef c() As Long, ByVal n As Long, ByVal a As Long, _
                    ByVal i0 As Long, ByVal j0 As Long)
    Dim i As Long, j As Long, length As Long, closed As Boolean, x As Long, y As Long
    If p(a - 1) <> p(a) Or p(a - 2) <> p(a) Or p(a + 1) = 0 Then Exit Sub
    If a + 2 <= n Then If c(a + 2) <> 0 Then Exit Sub
    i = IIf(i0 = 0, a + 1, i0): j = IIf(j0 = 0, a + 1, j0)
    If flag(i, j) <> 0 Or IsTotal(p(a + 1)) Or IsFixedValue(p(a)) Then Exit Sub
    CrossRun p(a + 1), i, j, (j0 = 0), length, closed, x, y
    If length > 1 Then Exit Sub
    flag(i, j) = 3
    AddReview 4, k, i, j, i, j, "Last formula in the line differs", ExpectedAt(k, p(a), i, j), ActualAt(k, i, j), _
              Difference(p(a), p(a + 1)) & " from the " & IIf(j0 = 0, "row", "column") & " it ends."
End Sub

' =0 or ="exact": the same in several cells, but no pattern that a neighbor could break.
Private Function IsFixedValue(ByVal id As Long) As Boolean
    Dim s As String, a As Long, b As Long
    modWorkbookAnalysis.GetPatternText id, s
    If Len(s) > 200 Then Exit Function
    a = InStr(s, """")
    Do While a > 0
        b = InStr(a + 1, s, """")
        If b = 0 Then Exit Do
        s = Left$(s, a - 1) & Mid$(s, b + 1)
        a = InStr(s, """")
    Loop
    IsFixedValue = Not (s Like "*[A-Za-z]*")
End Function

Private Function IsTotal(ByVal id As Long) As Boolean
    Dim s As String
    modWorkbookAnalysis.GetPatternText id, s
    s = UCase$(Left$(s, 12))
    IsTotal = (s Like "=SUM(*" Or s Like "=SUBTOTAL(*" Or s Like "=AGGREGATE(*" Or s Like "=AVERAGE(*" Or s Like "=+SUM(*")
End Function

Private Function Difference(ByVal a As Long, ByVal b As Long) As String
    Dim s As String, t As String
    modWorkbookAnalysis.GetPatternText a, s
    modWorkbookAnalysis.GetPatternText b, t
    Difference = IIf(WithoutNumbers(s) = WithoutNumbers(t), "Only a typed number differs", "Different formula")
End Function

' The R1C1 text with every typed number replaced by 0. Text in quotes, names and references stay as they are.
Private Function WithoutNumbers(ByVal f As String) As String
    Dim i As Long, n As Long, a As Long, ch As String, out As String
    n = Len(f): i = 1
    Do While i <= n
        ch = Mid$(f, i, 1): a = i
        If ch = """" Or ch = "'" Then
            i = InStr(i + 1, f, ch)
            If i = 0 Then i = n
            i = i + 1
            out = out & Mid$(f, a, i - a)
        ElseIf ch Like "[A-Za-z_\[]" Then
            Do While i <= n
                ch = Mid$(f, i, 1)
                If ch = "[" Then
                    i = InStr(i, f, "]")
                    If i = 0 Then i = n
                ElseIf Not (ch Like "[A-Za-z0-9_.\]") Then
                    Exit Do
                End If
                i = i + 1
            Loop
            out = out & Mid$(f, a, i - a)
        ElseIf ch Like "[0-9.]" Then
            Do While i <= n
                If Not (Mid$(f, i, 1) Like "[0-9.Ee]") Then Exit Do
                i = i + 1
            Loop
            out = out & "0"
        Else
            out = out & ch
            i = i + 1
        End If
    Loop
    WithoutNumbers = out
End Function

' The formula the pattern calls for in this cell, in A1 form.
Private Function ExpectedAt(ByVal k As Long, ByVal id As Long, ByVal i As Long, ByVal j As Long) As String
    Dim s As String
    modWorkbookAnalysis.GetPatternText id, s
    ExpectedAt = InA1(s, mG(k).r0 + i - 1, mG(k).c0 + j - 1)
End Function

' R1C1 text to A1 text for the cell in row r, column c: RC[-1] becomes A5, R1C becomes B$1. Excel's own
' ConvertFormula stops at 255 characters and writes the workbook's name into every sheet reference.
' Quoted text, names, functions and table references are copied as they are.
Private Function InA1(ByVal f As String, ByVal r As Long, ByVal c As Long) As String
    Dim i As Long, n As Long, a As Long, ch As String, out As String, rowText As String, colText As String, e As Long
    n = Len(f): i = 1
    Do While i <= n
        ch = Mid$(f, i, 1): a = i
        If ch = """" Or ch = "'" Then
            i = InStr(i + 1, f, ch)
            If i = 0 Then i = n
            i = i + 1
            out = out & Mid$(f, a, i - a)
        ElseIf ch Like "[A-Za-z_\[]" Then
            rowText = "": colText = "": e = i
            If ch = "R" Then rowText = AxisText(f, e, r, True)
            If Mid$(f, e, 1) = "C" Then colText = AxisText(f, e, c, False)
            If e > i And Not (Mid$(f, e, 1) Like "[A-Za-z0-9_.(\!]") And Mid$(f, e, 1) <> "[" Then
                If Len(rowText) = 0 Or Len(colText) = 0 Then
                    out = out & rowText & colText      ' a whole row or column: R5 is $5:$5
                    If Mid$(f, e, 1) <> ":" And Right$(Left$(f, i - 1), 1) <> ":" Then out = out & ":" & rowText & colText
                Else
                    out = out & colText & rowText
                End If
                i = e
            Else
                Do While i <= n
                    ch = Mid$(f, i, 1)
                    If ch = "[" Then
                        i = InStr(i, f, "]")
                        If i = 0 Then i = n
                    ElseIf Not (ch Like "[A-Za-z0-9_.\]") Then
                        Exit Do
                    End If
                    i = i + 1
                Loop
                out = out & Mid$(f, a, i - a)
            End If
        ElseIf ch Like "[0-9]" Then                    ' 1E5: the E is not a name
            Do While i <= n
                If Not (Mid$(f, i, 1) Like "[0-9.Ee]") Then Exit Do
                i = i + 1
            Loop
            out = out & Mid$(f, a, i - a)
        Else
            out = out & ch
            i = i + 1
        End If
    Loop
    InA1 = out
End Function

' One half of a reference, from the R or C at e: R[-1] and R are relative, R5 is fixed. Moves e past it.
Private Function AxisText(ByVal f As String, ByRef e As Long, ByVal here As Long, ByVal isRow As Boolean) As String
    Dim b As Long, x As Long, size As Long, fixed As Boolean, s As String
    size = IIf(isRow, 1048576, 16384)
    x = here
    b = e + 1
    If Mid$(f, b, 1) = "[" Then
        e = InStr(b, f, "]")
        If e = 0 Then e = Len(f)
        s = Mid$(f, b + 1, e - b - 1)
        If Not IsNumeric(s) Then e = b - 1: Exit Function      ' R[Name]: a table called R
        x = here + CLng(s)
        e = e + 1
    Else
        e = b
        Do While Mid$(f, e, 1) Like "[0-9]"
            e = e + 1
        Loop
        If e - b > 7 Then e = b - 1: Exit Function
        If e > b Then x = CLng(Mid$(f, b, e - b)): fixed = True
    End If
    If x < 1 Then x = x + size                         ' Excel wraps around the edge of the sheet
    If x > size Then x = x - size
    AxisText = IIf(fixed, "$", "") & IIf(isRow, CStr(x), modProblems.ColumnLetters(x))
End Function

Private Function ActualAt(ByVal k As Long, ByVal i As Long, ByVal j As Long) As String
    modWorkbookAnalysis.GetFormulaText k, mG(k).r0 + i - 1, mG(k).c0 + j - 1, ActualAt
End Function

' ----------------------------------------------------------------------------
'  Markers and counts, in reading order, so "earlier" means above or to the left
' ----------------------------------------------------------------------------
Private Sub Mark(ByVal k As Long, ByRef pivot() As Boolean)
    Dim i As Long, j As Long, id As Long, m As Long, L As Boolean, u As Boolean, first As Boolean
    Dim inRow As Long, rowPat As Long, oneOnly As Boolean
    With mG(k)
        For i = 1 To nr
            inRow = 0: rowPat = 0: oneOnly = True
            For j = 1 To nc
                m = 0
                Select Case kind(i, j)
                    Case modWorkbookAnalysis.K_FORMULA
                        id = pat(i, j)
                        L = False: u = False
                        If j > 1 Then L = (pat(i, j - 1) = id And arr(i, j - 1) = arr(i, j))
                        If i > 1 Then u = (pat(i - 1, j) = id And arr(i - 1, j) = arr(i, j))
                        first = (mF(id).cells = 0)
                        If first Then
                            mF(id).sheet = k: mF(id).r = .r0 + i - 1: mF(id).c = .c0 + j - 1
                            mF(id).what = IIf(arr(i, j) = 1, BLK_SPILL, IIf(arr(i, j) = 3, BLK_OLD, BLK_FORMULA))
                            mFirstCount = mFirstCount + 1
                            mFirst(mFirstCount) = id
                            .stat(ST_DISTINCT) = .stat(ST_DISTINCT) + 1
                        End If
                        mF(id).cells = mF(id).cells + 1
                        .stat(ST_FORMULAS) = .stat(ST_FORMULAS) + 1
                        If arr(i, j) = 1 Then
                            m = MK_ANCHOR + IIf(L, 1, 0) + IIf(u, 2, 0)
                            .stat(ST_ANCHORS) = .stat(ST_ANCHORS) + 1
                        ElseIf arr(i, j) = 3 Then
                            m = MK_OLDARRAY
                            .stat(ST_OLDARRAYS) = .stat(ST_OLDARRAYS) + 1
                        ElseIf flag(i, j) = 1 Then
                            m = MK_BREAK
                            .stat(ST_BREAKS) = .stat(ST_BREAKS) + 1
                        ElseIf L And u Then
                            m = MK_BOTH
                        ElseIf L Then
                            m = MK_LEFT
                        ElseIf u Then
                            m = MK_ABOVE
                        Else
                            m = IIf(first, MK_NEW, MK_REPEAT)
                        End If
                        If arr(i, j) = 0 Then
                            inRow = inRow + 1
                            If rowPat = 0 Then rowPat = id
                            If id <> rowPat Then oneOnly = False
                        End If
                    Case modWorkbookAnalysis.K_FILLED
                        If arr(i, j) = 4 Then
                            m = MK_OLDFILL: .stat(ST_OLDFILL) = .stat(ST_OLDFILL) + 1
                        Else
                            m = MK_SPILLED: .stat(ST_SPILLED) = .stat(ST_SPILLED) + 1
                        End If
                    Case modWorkbookAnalysis.K_NUMBER
                        If flag(i, j) = 2 Then
                            m = MK_OVER: .stat(ST_OVER) = .stat(ST_OVER) + 1
                        Else
                            m = IIf(usedBy(i, j) > 0, MK_USED, MK_UNUSED)
                        End If
                    Case modWorkbookAnalysis.K_TEXT: m = MK_TEXT
                    Case modWorkbookAnalysis.K_OTHER: m = MK_OTHER
                End Select
                If m > 0 Then
                    .stat(ST_OCCUPIED) = .stat(ST_OCCUPIED) + 1
                    If pivot(i, j) And (m = MK_USED Or m = MK_UNUSED Or m = MK_TEXT Or m = MK_OTHER) Then m = MK_PIVOT
                    If VarType(v(i, j)) = IS_ERROR Then
                        m = m + MK_ERROR
                        .stat(ST_ERRORS) = .stat(ST_ERRORS) + 1
                    End If
                    .code(i, j) = m
                End If
            Next j
            If inRow > 1 Then
                .stat(ST_ROWS) = .stat(ST_ROWS) + 1
                If oneOnly Then .stat(ST_ROWSONE) = .stat(ST_ROWSONE) + 1
            End If
        Next i
    End With
End Sub

' ----------------------------------------------------------------------------
'  Blocks: from each cell not yet in one, grow a rectangle right-then-down and
'  down-then-right, and keep the larger.
' ----------------------------------------------------------------------------
Private Sub FindBlocks(ByVal k As Long)
    Dim i As Long, j As Long, id As Long, w As Long, h As Long, w2 As Long, h2 As Long, a As Long, b As Long, n As Long
    Dim taken() As Boolean
    ReDim taken(1 To nr, 1 To nc)
    For i = 1 To nr
        For j = 1 To nc
            If Not taken(i, j) Then
                id = PlainPattern(i, j)
                If id > 0 Then
                    w = 1
                    Do While Fits(id, taken, i, j + w, i, j + w): w = w + 1: Loop
                    h = 1
                    Do While Fits(id, taken, i + h, j, i + h, j + w - 1): h = h + 1: Loop
                    h2 = 1
                    Do While Fits(id, taken, i + h2, j, i + h2, j): h2 = h2 + 1: Loop
                    w2 = 1
                    If h2 > h Then
                        Do While Fits(id, taken, i, j + w2, i + h2 - 1, j + w2): w2 = w2 + 1: Loop
                        If CDbl(w2) * h2 > CDbl(w) * h Then w = w2: h = h2
                    End If
                    For a = i To i + h - 1
                        For b = j To j + w - 1
                            taken(a, b) = True
                        Next b
                    Next a
                    AddBlock k, id, BLK_FORMULA, i, j, i + h - 1, j + w - 1, CDbl(h) * w
                End If
            End If
        Next j
    Next i
    For n = 1 To mBCount
        If mB(n).sheet = k Then
            With mG(k)
                .stat(ST_BLOCKS) = .stat(ST_BLOCKS) + 1
                If mB(n).cells = 1 Then
                    .stat(ST_SINGLE) = .stat(ST_SINGLE) + 1
                Else
                    .stat(ST_INBLOCKS) = .stat(ST_INBLOCKS) + mB(n).cells
                End If
                If mB(n).cells > .stat(ST_LARGEST) Then .stat(ST_LARGEST) = mB(n).cells
            End With
            With mF(mB(n).pat)
                .blocks = .blocks + 1
                If .biggest = 0 Then
                    .biggest = n
                ElseIf mB(n).cells > mB(.biggest).cells Then
                    .biggest = n
                End If
            End With
        End If
    Next n
End Sub

Private Function Fits(ByVal id As Long, ByRef taken() As Boolean, ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long) As Boolean
    Dim i As Long, j As Long
    If i2 > nr Or j2 > nc Then Exit Function
    For i = i1 To i2
        For j = j1 To j2
            If taken(i, j) Then Exit Function
            If pat(i, j) <> id Or arr(i, j) <> 0 Then Exit Function
        Next j
    Next i
    Fits = True
End Function

Private Sub AddBlock(ByVal k As Long, ByVal id As Long, ByVal what As Long, ByVal i1 As Long, ByVal j1 As Long, _
                     ByVal i2 As Long, ByVal j2 As Long, ByVal formulas As Double)
    mBCount = mBCount + 1
    If mBCount > UBound(mB) Then ReDim Preserve mB(1 To mBCount * 2)
    With mB(mBCount)
        .sheet = k: .pat = id: .what = what
        .r1 = mG(k).r0 + i1 - 1: .c1 = mG(k).c0 + j1 - 1
        .r2 = mG(k).r0 + i2 - 1: .c2 = mG(k).c0 + j2 - 1
        .formulas = formulas
        .cells = CDbl(i2 - i1 + 1) * (j2 - j1 + 1)
    End With
End Sub

' ----------------------------------------------------------------------------
'  The review list
' ----------------------------------------------------------------------------
' Errors that start here, once per distinct formula.
Private Sub ListErrors(ByVal k As Long)
    Dim at() As Long, n As Long, x As Long, i As Long, j As Long, id As Long, cells() As Long
    modWorkbookAnalysis.GetItemCells modWorkbookAnalysis.C_ERR_START, k, at, n
    If n = 0 Then Exit Sub
    ReDim cells(0 To mFCount)
    For x = 1 To n
        id = pat(at(1, x) - mG(k).r0 + 1, at(2, x) - mG(k).c0 + 1)
        cells(id) = cells(id) + 1
    Next x
    For x = 1 To n
        i = at(1, x) - mG(k).r0 + 1: j = at(2, x) - mG(k).c0 + 1
        id = pat(i, j)
        If cells(id) > 0 Then
            AddReview 3, k, i, j, i, j, "Error starts here", "", ActualAt(k, i, j), modProblems.ErrorText(v(i, j)) & _
                      IIf(cells(id) > 1, " in " & Format$(cells(id), "#,##0") & " cells with this formula; this is the first.", ".")
            cells(id) = 0
        End If
    Next x
End Sub

Private Sub AddReview(ByVal rank As Long, ByVal k As Long, ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long, _
                      ByVal what As String, ByVal expected As String, ByVal actual As String, ByVal why As String)
    mRCount = mRCount + 1
    If mRCount > UBound(mR) Then ReDim Preserve mR(1 To mRCount * 2)
    With mR(mRCount)
        .rank = rank: .sheet = k
        .r1 = mG(k).r0 + i1 - 1: .c1 = mG(k).c0 + j1 - 1
        .r2 = mG(k).r0 + i2 - 1: .c2 = mG(k).c0 + j2 - 1
        .what = what: .expected = expected: .actual = actual: .why = why
    End With
End Sub

' By rank, keeping the order found within a rank: one pass per rank.
Private Sub SortReview()
    Dim s() As TReview, rank As Long, x As Long, n As Long
    If mRCount = 0 Then Exit Sub
    ReDim s(1 To mRCount)
    For rank = 1 To 5
        For x = 1 To mRCount
            If mR(x).rank = rank Then n = n + 1: s(n) = mR(x)
        Next x
    Next rank
    mR = s
End Sub

' ----------------------------------------------------------------------------
'  Results, for the report, the painter and the window. Subs that fill their
'  arguments where possible: a worksheet cell cannot call a Sub.
' ----------------------------------------------------------------------------
Public Function MapReady() As Boolean
    MapReady = mDone
End Function

Public Sub GetMapBook(ByRef bookName As String, ByRef sheets As Long)
    bookName = mBookName: sheets = mSheets
End Sub

Public Sub GetMapSheet(ByVal k As Long, ByRef name As String, ByRef mapped As Boolean, ByRef r0 As Long, ByRef c0 As Long, _
                       ByRef rows As Long, ByRef cols As Long)
    With mG(k)
        name = .name: mapped = .mapped
        r0 = .r0: c0 = .c0: rows = .nr: cols = .nc
    End With
End Sub

Public Sub GetMapCodes(ByVal k As Long, ByRef code() As Byte)
    code = mG(k).code
End Sub

Public Function MapStat(ByVal k As Long, ByVal st As Long) As Double
    If modXLEdgeHelpers.FromCell() Or Not mDone Then Exit Function
    MapStat = mG(k).stat(st)
End Function

' For tests: the marker drawn for one cell, "" when blank.
Public Function MapMarkerAt(ByVal k As Long, ByVal r As Long, ByVal c As Long) As String
    If modXLEdgeHelpers.FromCell() Or Not mDone Then Exit Function
    Dim t() As String
    With mG(k)
        If r < .r0 Or c < .c0 Or r >= .r0 + .nr Or c >= .c0 + .nc Then Exit Function
        GetMarkerTexts t
        MapMarkerAt = t(.code(r - .r0 + 1, c - .c0 + 1))
    End With
End Function

' k = 0: all mapped sheets together.
Public Function MapReading(ByVal k As Long) As String
    If modXLEdgeHelpers.FromCell() Or Not mDone Then Exit Function
    Dim calc As Double, bad As Double, share As Double
    With mG(k)
        calc = .stat(ST_FORMULAS) + .stat(ST_SPILLED) + .stat(ST_OLDFILL)
        If calc = 0 Then MapReading = "No formulas": Exit Function
        If calc < READ_MIN_CELLS Then MapReading = "Too few to judge": Exit Function
        bad = .stat(ST_BREAKS) + .stat(ST_OVER)
        share = .stat(ST_INBLOCKS) / calc
        If bad >= READ_BAD_COUNT And bad >= READ_BAD_BREAKS * .stat(ST_FORMULAS) Then
            MapReading = "Inconsistent"
        ElseIf share < READ_ONEOFF_SHARE Then
            MapReading = "Mostly one-off"
        ElseIf bad = 0 And share >= READ_GOOD_SHARE Then
            MapReading = "Consistent"
        Else
            MapReading = "Mixed"
        End If
    End With
End Function

' 1..n x 1..8: rank, sheet, cell, finding, expected, actual, why, blank for a comment. Empty when there are none.
Public Sub GetReviewRows(ByRef rows As Variant)
    Dim out() As Variant, x As Long
    rows = Empty
    If mRCount = 0 Then Exit Sub
    ReDim out(1 To mRCount, 1 To 8)
    For x = 1 To mRCount
        With mR(x)
            out(x, 1) = mG(.sheet).name
            out(x, 2) = AreaText(.r1, .c1, .r2, .c2)
            out(x, 3) = .rank
            out(x, 4) = .what: out(x, 5) = Left$(.actual, 8000): out(x, 6) = Left$(.expected, 8000)
            out(x, 7) = .why: out(x, 8) = ""
        End With
    Next x
    rows = out
End Sub

' One line per distinct formula: sheet, first cell, kind, formula, cells, blocks, largest block, reviewed, comment.
Public Sub GetFormulaRows(ByRef rows As Variant)
    Dim out() As Variant, x As Long, s As String
    rows = Empty
    If mFirstCount = 0 Then Exit Sub
    ReDim out(1 To mFirstCount, 1 To 9)
    For x = 1 To mFirstCount
        With mF(mFirst(x))
            modWorkbookAnalysis.GetFormulaText .sheet, .r, .c, s
            out(x, 1) = mG(.sheet).name
            out(x, 2) = AreaText(.r, .c, .r, .c)
            out(x, 3) = KindText(.what)
            out(x, 4) = Left$(s, 8000)
            out(x, 5) = .cells: out(x, 6) = .blocks
            out(x, 7) = AreaText(mB(.biggest).r1, mB(.biggest).c1, mB(.biggest).r2, mB(.biggest).c2)
            out(x, 8) = "": out(x, 9) = ""
        End With
    Next x
    rows = out
End Sub

' One line per block, up to maxRows: sheet, cells, kind, formula cells, all cells, rows, columns, formula.
Public Sub GetBlockRows(ByVal maxRows As Long, ByRef rows As Variant, ByRef total As Long)
    Dim out() As Variant, x As Long, n As Long, s As String
    rows = Empty: total = mBCount
    n = mBCount
    If n > maxRows Then n = maxRows
    If n = 0 Then Exit Sub
    ReDim out(1 To n, 1 To 8)
    For x = 1 To n
        With mB(x)
            modWorkbookAnalysis.GetFormulaText .sheet, .r1, .c1, s
            out(x, 1) = mG(.sheet).name
            out(x, 2) = AreaText(.r1, .c1, .r2, .c2)
            out(x, 3) = KindText(.what)
            out(x, 4) = .formulas: out(x, 5) = .cells
            out(x, 6) = .r2 - .r1 + 1: out(x, 7) = .c2 - .c1 + 1
            out(x, 8) = Left$(s, 8000)
        End With
    Next x
    rows = out
End Sub

' The ranges filled by dynamic arrays on one sheet: a(1..4, n) = r1 c1 r2 c2.
Public Sub GetSpillAreas(ByVal k As Long, ByRef a() As Long, ByRef n As Long)
    Dim x As Long
    n = 0
    ReDim a(1 To 4, 1 To mBCount + 1)
    For x = 1 To mBCount
        If mB(x).sheet = k And mB(x).what = BLK_SPILL And mB(x).cells > 1 Then
            n = n + 1
            a(1, n) = mB(x).r1: a(2, n) = mB(x).c1: a(3, n) = mB(x).r2: a(4, n) = mB(x).c2
        End If
    Next x
End Sub

' Totals that must agree if the map is right: what, left, right, difference. The left side counts the
' finished map again; the right side comes from Excel or from Workbook Analysis.
Public Function MapChecks() As Variant
    If modXLEdgeHelpers.FromCell() Or Not mDone Then Exit Function
    Dim a(1 To 6, 1 To 4) As Variant, n(0 To 63) As Double, k As Long, i As Long, j As Long, x As Long
    Dim excelCount As Double, m As Long, formulas As Double, inBlocks As Double, inList As Double, occupied As Double
    For k = 1 To mSheets
        If mG(k).mapped And mG(k).nr > 0 Then
            With mG(k)
                For j = 1 To .nc
                    For i = 1 To .nr
                        n(.code(i, j)) = n(.code(i, j)) + 1
                    Next i
                Next j
                excelCount = excelCount + Application.WorksheetFunction.CountA(.ws.cells(.r0, .c0).Resize(.nr, .nc))
            End With
        End If
    Next k
    For x = 1 To 63
        occupied = occupied + n(x)
        m = x And (MK_ERROR - 1)
        If m <= MK_BREAK Or (m >= MK_ANCHOR And m < MK_SPILLED) Or m = MK_OLDARRAY Then formulas = formulas + n(x)
    Next x
    For x = 1 To mBCount: inBlocks = inBlocks + mB(x).formulas: Next x
    For x = 1 To mFirstCount: inList = inList + mF(mFirst(x)).cells: Next x
    a(1, 1) = "Marked cells = Excel's own count of occupied cells (COUNTA)"
    a(1, 2) = occupied: a(1, 3) = excelCount
    a(2, 1) = "Formula markers = formulas counted by Workbook Analysis"
    a(2, 2) = formulas: a(2, 3) = modWorkbookAnalysis.CountOf(modWorkbookAnalysis.C_FORMULAS)
    a(3, 1) = "Formula cells in blocks = formula markers"
    a(3, 2) = inBlocks: a(3, 3) = formulas
    a(4, 1) = "Formula cells in the checklist = formula markers"
    a(4, 2) = inList: a(4, 3) = formulas
    a(5, 1) = "Lines in the checklist = distinct formulas counted by Workbook Analysis"
    a(5, 2) = mFirstCount: a(5, 3) = modWorkbookAnalysis.CountOf(modWorkbookAnalysis.C_DISTINCT)
    a(6, 1) = "Spilled and array-filled markers = filled cells counted by Workbook Analysis"
    a(6, 2) = n(MK_SPILLED) + n(MK_OLDFILL) + n(MK_SPILLED + MK_ERROR) + n(MK_OLDFILL + MK_ERROR)
    a(6, 3) = modWorkbookAnalysis.CountOf(modWorkbookAnalysis.C_SPILLED)
    For x = 1 To 6
        a(x, 4) = a(x, 2) - a(x, 3)
    Next x
    MapChecks = a
End Function

'#TEST-HOOKS-BEGIN  (removed from release builds)
Public Function TestHook_InA1(ByVal f As String, ByVal r As Long, ByVal c As Long) As String
    TestHook_InA1 = InA1(f, r, c)
End Function
'#TEST-HOOKS-END

' ----------------------------------------------------------------------------
'  How each marker looks
' ----------------------------------------------------------------------------
' t(marker), and t(marker + MK_ERROR) for a cell showing an error.
Public Sub GetMarkerTexts(ByRef t() As String)
    Dim x As Variant, m As Long
    ReDim t(0 To 63)
    For Each x In Array("*", "<", "^", "+", "R", "x", "!", "#", "#<", "#^", "#+", ChrW$(183), "{", "}", "n", "u", "p", "t", "b")
        m = m + 1
        t(m) = x
        t(m + MK_ERROR) = x & "E"
    Next x
End Sub

Public Sub GetMarkerLook(ByVal m As Long, ByRef fill As Long, ByRef ink As Long, ByRef meaning As String)
    ink = RGB(32, 32, 32)
    If m > MK_ERROR Then
        fill = RGB(200, 30, 30): ink = vbWhite
        meaning = "The cell shows an error. The marker before the E says what the cell is, for example <E."
        Exit Sub
    End If
    Select Case m
        Case MK_NEW: fill = RGB(214, 92, 173): meaning = "New formula: not a copy of the cell above or to the left. Read these."
        Case MK_LEFT: fill = RGB(169, 215, 142): meaning = "Copy of the formula to the left"
        Case MK_ABOVE: fill = RGB(169, 215, 142): meaning = "Copy of the formula above"
        Case MK_BOTH: fill = RGB(169, 215, 142): meaning = "Copy of both"
        Case MK_REPEAT: fill = RGB(94, 190, 180): meaning = "Repeat: the same formula as an earlier cell on this sheet that does not touch it"
        Case MK_BREAK: fill = RGB(255, 140, 0): meaning = "Break: a formula that differs from matching formulas on both sides of it"
        Case MK_OVER: fill = RGB(255, 140, 0): meaning = "Typed over: a typed number between matching formulas"
        Case MK_ANCHOR: fill = RGB(91, 155, 224): meaning = "Dynamic array formula. #< #^ #+ : a copy of the one to the left, above, or both"
        Case MK_ANCHOR + 1 To MK_SPILLED - 1: fill = RGB(91, 155, 224): meaning = "Dynamic array formula copied from a neighbor"
        Case MK_SPILLED: fill = RGB(91, 155, 224): meaning = "Filled by the dynamic array formula: same color, and the whole range is outlined"
        Case MK_OLDARRAY: fill = RGB(178, 152, 220): meaning = "Old-style {array} formula over several cells, or a What-If data table"
        Case MK_OLDFILL: fill = RGB(178, 152, 220): meaning = "Filled by the old-style array or data table"
        Case MK_USED: fill = RGB(255, 226, 90): meaning = "Typed number that a formula uses"
        Case MK_UNUSED: fill = RGB(255, 246, 200): meaning = "Typed number that no formula in the workbook uses"
        Case MK_PIVOT: fill = RGB(208, 206, 206): meaning = "PivotTable output"
        Case MK_TEXT: fill = RGB(237, 237, 237): meaning = "Typed text (shows the text itself when labels are on)"
        Case MK_OTHER: fill = RGB(190, 235, 240): meaning = "Typed TRUE, FALSE or error value"
    End Select
End Sub

Private Function KindText(ByVal what As Long) As String
    KindText = Choose(what, "Formula", "Dynamic array", "Old array or data table")
End Function

Private Function AreaText(ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long) As String
    AreaText = modProblems.ColumnLetters(c1) & r1
    If r2 > r1 Or c2 > c1 Then AreaText = AreaText & ":" & modProblems.ColumnLetters(c2) & r2
End Function
