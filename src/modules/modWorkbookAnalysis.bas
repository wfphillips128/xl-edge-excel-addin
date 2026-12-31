Attribute VB_Name = "modWorkbookAnalysis"
Option Explicit
Option Private Module

' ============================================================================
'  modWorkbookAnalysis
'  Workbook Analysis: what is in this workbook, item by item, for all sheets or
'  only the ones you choose. The idea follows Microsoft's Inquire add-in; the
'  rules were worked out from its results on a test workbook, and changed where
'  they mislead (spilled arrays above all).
'
'  HOW IT WORKS
'   1. Each sheet is read ONCE into arrays (formulas and values).
'   2. Each distinct formula is read once (modAnalysisParse).
'   3. Every reference is marked on a map of its sheet, so "used" and "unused"
'      are always judged over the WHOLE workbook.
'   4. Results are counted per sheet. Choosing sheets only changes which counts
'      are added up, so the filter is instant and never changes a result.
'
'  WHY IT IS FAST. Marking =SUM(A$1:A5000) cell by cell, once for each of 5000
'  rows, is 12 million steps. Instead only the corners of each range are marked
'  (a "difference array") and one running total at the end gives every cell's
'  count. Questions such as "does this range contain a blank?" use running
'  totals the same way: four look-ups, whatever the size of the range.
'
'  It only reads. Nothing in the analysed workbook is changed.
' ============================================================================

' ---- limits: reported in the results whenever one is reached
Public Const MAX_SHEET_CELLS As Double = 5000000
Public Const MAX_TOTAL_CELLS As Double = 8000000
Public Const MAX_LISTED As Long = 10000             ' rows kept per item per sheet; counts are always complete

' ---- items (the numbers are only labels; the order shown is set in SetupItems)
Public Const C_LINKS As Long = 1
Public Const C_CONNECTIONS As Long = 2
Public Const C_DDE As Long = 3
Public Const C_VISIBLE As Long = 4
Public Const C_HIDDEN As Long = 5
Public Const C_VERYHIDDEN As Long = 6
Public Const C_FORMULAS As Long = 7
Public Const C_ARR_OLD As Long = 8
Public Const C_ARR_SPILL As Long = 9
Public Const C_ARR_ONE As Long = 10
Public Const C_ERRORS As Long = 11
Public Const C_ERR_START As Long = 12
Public Const C_LOGICAL As Long = 13
Public Const C_NUMERIC As Long = 14
Public Const C_DATE As Long = 15
Public Const C_TEXT As Long = 16
Public Const C_NUMCONST As Long = 17
Public Const C_NUMCONST_X As Long = 18
Public Const C_TXTCONST As Long = 19
Public Const C_NESTEDIF As Long = 20
Public Const C_NOREF As Long = 21
Public Const C_REFBLANK As Long = 22
Public Const C_REFHIDDEN As Long = 23
Public Const C_REFTEXT As Long = 24
Public Const C_REFEXT As Long = 25
Public Const C_ASTEXT As Long = 26
Public Const C_PLUS As Long = 27
Public Const C_MINUS As Long = 28
Public Const C_ONEOFF As Long = 29
Public Const C_COPIED As Long = 30
Public Const C_DISTINCT As Long = 31
Public Const C_INCONSISTENT As Long = 32
Public Const C_TYPEDOVER As Long = 33
Public Const C_OCCUPIED As Long = 34
Public Const C_TYPEDNUM As Long = 35
Public Const C_TYPEDTEXT As Long = 36
Public Const C_TYPEDOTHER As Long = 37
Public Const C_SPILLED As Long = 38
Public Const C_DEPENDENTS As Long = 39
Public Const C_USED As Long = 40
Public Const C_UNUSED As Long = 41
Public Const C_COMMENTS As Long = 42
Public Const C_VALIDATION As Long = 43
Public Const C_CONDFORMAT As Long = 44
Public Const C_TEXTNUM As Long = 45
Public Const C_INVISIBLE As Long = 46
Public Const C_MERGED As Long = 47
Public Const C_UNLOCKED As Long = 48
Public Const C_BLANK As Long = 49
Public Const C_BLANKREF As Long = 50
Public Const C_HIDDENRC As Long = 51
Public Const C_NAMES As Long = 52
Public Const C_NAMEERR As Long = 53
Public Const C_WARNINGS As Long = 54
Public Const ITEM_COUNT As Long = 54

' ---- what a cell holds (also read by modModelMap)
Public Const K_BLANK As Byte = 0
Public Const K_NUMBER As Byte = 1
Public Const K_TEXT As Byte = 2
Public Const K_OTHER As Byte = 3                   ' typed TRUE/FALSE or a typed error
Public Const K_FORMULA As Byte = 4
Public Const K_FILLED As Byte = 5                  ' filled by an array formula in another cell

' ---- kinds of array block
Public Const ARR_SPILL As Long = 1
Public Const ARR_OLD As Long = 2
Public Const ARR_DATATABLE As Long = 3

Private Const VALUE_ERROR As Long = 10              ' VarType results
Private Const CHUNK As Long = 512

Private Type TSheet
    ws As Worksheet
    name As String
    visible As Long
    r0 As Long: c0 As Long                          ' top-left cell of the scanned area
    nr As Long: nc As Long                          ' its size; 0 = empty sheet
    wholeRows As Long                               ' rows it should have had, when cut short
    f As Variant                                    ' formulas (A1), as displayed
    v As Variant                                    ' values
    kind() As Byte
    pat() As Long                                   ' which distinct formula
    occ() As Long                                   ' running totals: occupied, text, error cells
    txt() As Long
    err() As Long
    used() As Long                                  ' how many references reach the cell
    hidR() As Long                                  ' running totals of hidden rows / columns
    hidC() As Long
End Type

Private Type TPattern
    text As String
    sheet As Long
    count As Long
    p As TParsed
End Type

Private Type THit
    item As Long
    sheet As Long                                   ' 0 = belongs to the whole workbook
    r1 As Long: c1 As Long: r2 As Long: c2 As Long  ' 0 = not a cell; r1 only = rows; c1 only = columns
    label As String                                 ' replaces the address (names, links ...)
    note As String
    nxt As Long                                     ' next hit of the same item and sheet
End Type

Private Type TName
    label As String
    scope As Long
    refersTo As String
    r1c1 As String
    sheet As Long                                   ' > 0: simply a range
    r1 As Long: c1 As Long: r2 As Long: c2 As Long
    parsed As Boolean
    done As Boolean                                 ' its fixed references are already marked
    busy As Boolean                                 ' guards against names that refer to each other
    p As TParsed
End Type

Private Type TTable
    sheet As Long
    r1 As Long: r2 As Long: c1 As Long: c2 As Long  ' whole table
    b1 As Long: b2 As Long                          ' body rows
End Type

Private mS() As TSheet
Private mSheetCount As Long
Private mPat() As TPattern
Private mPatCount As Long
Private mHash() As Long
Private mHits() As THit
Private mHitCount As Long
Private mCount() As Double                          ' (item, sheet)
Private mListed() As Long
Private mCut() As Boolean                           ' rows were left out of the list
Private mHead() As Long
Private mTail() As Long
Private mNm() As TName
Private mNameCount As Long
Private mTb() As TTable
Private mTableCount As Long
Private mSpills As Collection                       ' "sheet|row|col" -> index in mBlock
Private mBlock() As Long                            ' (1..6, n) r1 c1 r2 c2 sheet kind
Private mBlockCount As Long
Private mFilter() As Boolean
Private mNotes As Collection                        ' messages about limits and protected sheets
Private mDupNames As Boolean
Private mBook As String
Private mReady As Boolean

Private mTitle(1 To ITEM_COUNT) As String
Private mGroup(1 To ITEM_COUNT) As String
Private mHelp(1 To ITEM_COUNT) As String
Private mTab(1 To ITEM_COUNT) As String
Private mOrder(1 To ITEM_COUNT) As Long
Private mOrderCount As Long

' ----------------------------------------------------------------------------
'  Entry points
' ----------------------------------------------------------------------------
Public Sub UI_ShowWorkbookAnalysis()
    If ActiveWorkbook Is Nothing Then
        MsgBox "Open a workbook first.", vbInformation, "Workbook Analysis"
        Exit Sub
    End If
    ' One window at a time: this module holds one workbook's results, so two windows would
    ' overwrite each other's. A second click brings back the open window. If another workbook
    ' is active now, the old window closes and a new one opens over that workbook.
    Dim f As frmWorkbookAnalysis, i As Long
    For i = VBA.UserForms.count - 1 To 0 Step -1
        If TypeOf VBA.UserForms(i) Is frmWorkbookAnalysis Then
            Set f = VBA.UserForms(i)
            If mReady And mBook = ActiveWorkbook.name Then
                f.Show vbModeless
                f.SayAlreadyOpen
                Exit Sub
            End If
            Unload f
        End If
    Next i
    Set f = New frmWorkbookAnalysis
    modModernUI.CenterOnExcel f
    f.Show vbModeless                               ' modeless: look at cells while the list stays open
End Sub

' Reads the whole workbook. Raises an error if it cannot; nothing is left half-done.
Public Sub Analyze(ByVal wb As Workbook)
    If modXLEdgeHelpers.FromCell() Then Exit Sub    ' never from a worksheet cell
    Dim k As Long, errNum As Long, errTxt As String
    Release
    SetupItems
    On Error GoTo Failed
    mBook = wb.name
    Set mNotes = New Collection
    Set mSpills = New Collection
    modAnalysisParse.ResetLookups
    mSheetCount = wb.Worksheets.count
    ReDim mS(0 To mSheetCount)
    ReDim mCount(1 To ITEM_COUNT, 0 To mSheetCount)
    ReDim mListed(1 To ITEM_COUNT, 0 To mSheetCount)
    ReDim mCut(1 To ITEM_COUNT, 0 To mSheetCount)
    ReDim mHead(1 To ITEM_COUNT, 0 To mSheetCount)
    ReDim mTail(1 To ITEM_COUNT, 0 To mSheetCount)
    ReDim mFilter(0 To mSheetCount)
    ReDim mHits(1 To CHUNK)
    ReDim mPat(1 To CHUNK)
    ReDim mHash(0 To 4095)
    ReDim mBlock(1 To 6, 1 To CHUNK)
    For k = 0 To mSheetCount
        mFilter(k) = True
    Next k

    ReadSheetList wb
    ReadTables
    ReadNames wb
    For k = 1 To mSheetCount
        LoadSheet k
    Next k
    For k = 1 To mSheetCount
        CheckFormulas k
    Next k
    For k = 1 To mSheetCount
        CheckCells k
        CheckFormats k
        CheckObjects k
    Next k
    CheckNames
    CheckWorkbook wb
    modAnalysisParse.ReleaseLookups
    mReady = True
    Exit Sub
Failed:
    errNum = Err.Number: errTxt = Err.description
    Release
    If errNum = 7 Then errTxt = "not enough memory for a workbook this size."
    Err.Raise vbObjectError + 513, "Workbook Analysis", errTxt
End Sub

Public Sub Release()
    Erase mS, mPat, mHash, mHits, mCount, mListed, mCut, mHead, mTail, mNm, mTb, mBlock, mFilter
    mSheetCount = 0: mPatCount = 0: mHitCount = 0: mNameCount = 0: mTableCount = 0: mBlockCount = 0
    Set mSpills = Nothing: Set mNotes = Nothing
    mDupNames = False
    mReady = False
    modAnalysisParse.ReleaseLookups
End Sub

Public Function IsReady() As Boolean
    IsReady = mReady
End Function

Public Function BookName() As String
    If modXLEdgeHelpers.FromCell() Then Exit Function
    BookName = mBook
End Function

' ----------------------------------------------------------------------------
'  For Model Map, which draws what was read here. Subs that fill their arguments,
'  because a worksheet cell can call a Function but never a Sub.
' ----------------------------------------------------------------------------
Public Sub GetSheetArea(ByVal k As Long, ByRef ws As Worksheet, ByRef r0 As Long, ByRef c0 As Long, _
                        ByRef nr As Long, ByRef nc As Long)
    With mS(k)
        Set ws = .ws
        r0 = .r0: c0 = .c0: nr = .nr: nc = .nc
    End With
End Sub

' Copies one sheet's cells: what each holds, its distinct formula, how often it is used, its value.
Public Sub GetSheetCells(ByVal k As Long, ByRef kind() As Byte, ByRef pat() As Long, ByRef usedBy() As Long, ByRef v As Variant)
    kind = mS(k).kind
    pat = mS(k).pat
    usedBy = mS(k).used
    v = mS(k).v
End Sub

Public Sub GetFormulaText(ByVal k As Long, ByVal r As Long, ByVal c As Long, ByRef f As String)
    f = FormulaAt(k, r, c)
End Sub

' How many distinct formulas and array blocks there are, and any messages about limits.
Public Sub GetTotals(ByRef patterns As Long, ByRef arrayBlocks As Long, ByRef notes As Collection)
    patterns = mPatCount: arrayBlocks = mBlockCount
    Set notes = mNotes
End Sub

Public Sub GetPatternText(ByVal id As Long, ByRef r1c1 As String)
    r1c1 = mPat(id).text
End Sub

Public Sub GetArrayBlock(ByVal n As Long, ByRef k As Long, ByRef what As Long, ByRef r1 As Long, ByRef c1 As Long, _
                         ByRef r2 As Long, ByRef c2 As Long)
    r1 = mBlock(1, n): c1 = mBlock(2, n): r2 = mBlock(3, n): c2 = mBlock(4, n)
    k = mBlock(5, n): what = mBlock(6, n)
End Sub

' The cells listed for one item on one sheet: at(1, n) = row, at(2, n) = column.
Public Sub GetItemCells(ByVal item As Long, ByVal k As Long, ByRef at() As Long, ByRef n As Long)
    Dim h As Long
    n = 0
    If mListed(item, k) = 0 Then Exit Sub
    ReDim at(1 To 2, 1 To mListed(item, k))
    h = mHead(item, k)
    Do While h > 0
        n = n + 1
        at(1, n) = mHits(h).r1: at(2, n) = mHits(h).c1
        h = mHits(h).nxt
    Loop
End Sub

' ----------------------------------------------------------------------------
'  The worksheet filter: which sheets are listed and counted. "Used" was decided
'  over the whole workbook before this, so it does not change.
' ----------------------------------------------------------------------------
Public Function SheetNames() As Variant
    If modXLEdgeHelpers.FromCell() Or Not mReady Then Exit Function
    Dim a() As String, k As Long
    ReDim a(1 To mSheetCount)
    For k = 1 To mSheetCount
        a(k) = mS(k).name
    Next k
    SheetNames = a
End Function

Public Function SheetState(ByVal k As Long) As Long
    If mReady Then SheetState = mS(k).visible
End Function

Public Sub SelectSheet(ByVal k As Long, ByVal include As Boolean)
    If mReady And k >= 1 And k <= mSheetCount Then mFilter(k) = include
End Sub

Public Function SelectedCount() As Long
    Dim k As Long
    If Not mReady Then Exit Function
    For k = 1 To mSheetCount
        If mFilter(k) Then SelectedCount = SelectedCount + 1
    Next k
End Function

Public Function ScopeText() As String
    If modXLEdgeHelpers.FromCell() Or Not mReady Then Exit Function
    Dim k As Long, n As Long, s As String
    n = SelectedCount()
    If n = mSheetCount Then
        ScopeText = "All " & n & " worksheet" & IIf(n = 1, "", "s")
        Exit Function
    End If
    For k = 1 To mSheetCount
        If mFilter(k) Then s = s & IIf(Len(s) > 0, ", ", "") & mS(k).name
    Next k
    ScopeText = "FILTERED: " & n & " of " & mSheetCount & " worksheets" & IIf(n > 0, " (" & s & ")", "")
End Function

' ----------------------------------------------------------------------------
'  Results
' ----------------------------------------------------------------------------
Public Function ItemOrder(ByVal pos As Long) As Long            ' 0 past the last one
    If pos >= 1 And pos <= mOrderCount Then ItemOrder = mOrder(pos)
End Function
Public Function ItemTitle(ByVal item As Long) As String
    ItemTitle = mTitle(item)
End Function
Public Function ItemGroup(ByVal item As Long) As String
    ItemGroup = mGroup(item)
End Function
Public Function ItemHelp(ByVal item As Long) As String
    ItemHelp = mHelp(item)
End Function
Public Function ItemTab(ByVal item As Long) As String
    ItemTab = mTab(item)
End Function
' Counted but not listed: a list of every blank or occupied cell helps nobody.
Public Function CountOnly(ByVal item As Long) As Boolean
    CountOnly = (item = C_BLANK Or item = C_OCCUPIED Or item = C_DDE)
End Function

Public Function CountOf(ByVal item As Long) As Double
    If modXLEdgeHelpers.FromCell() Or Not mReady Then Exit Function
    Dim k As Long
    If item = C_WARNINGS Then CountOf = Warnings().count: Exit Function
    CountOf = mCount(item, 0)
    For k = 1 To mSheetCount
        If mFilter(k) Then CountOf = CountOf + mCount(item, k)
    Next k
End Function

Private Function ListedOf(ByVal item As Long) As Long
    Dim k As Long
    ListedOf = mListed(item, 0)
    For k = 1 To mSheetCount
        If mFilter(k) Then ListedOf = ListedOf + mListed(item, k)
    Next k
End Function

' True when a sheet had more than MAX_LISTED rows for the item (the count is still complete).
Public Function ListCut(ByVal item As Long) As Boolean
    Dim k As Long
    If Not mReady Or CountOnly(item) Or item = C_WARNINGS Then Exit Function
    For k = 1 To mSheetCount
        If mFilter(k) And mCut(item, k) Then ListCut = True
    Next k
End Function

' 1..n x 1..5: sheet, cell (or name), formula, value, note. Empty when there are none.
Public Function ItemRows(ByVal item As Long, ByVal maxRows As Long) As Variant
    If modXLEdgeHelpers.FromCell() Or Not mReady Then Exit Function
    Dim out() As Variant, n As Long, i As Long, k As Long, h As Long, w As Collection
    If item = C_WARNINGS Then
        Set w = Warnings()
        If w.count = 0 Then Exit Function
        ReDim out(1 To w.count, 1 To 5)
        For i = 1 To w.count
            out(i, 1) = "": out(i, 2) = "": out(i, 3) = "": out(i, 4) = "": out(i, 5) = w(i)
        Next i
        ItemRows = out
        Exit Function
    End If
    n = ListedOf(item)
    If n > maxRows Then n = maxRows
    If n = 0 Then Exit Function
    ReDim out(1 To n, 1 To 5)
    For k = 0 To mSheetCount
        If k = 0 Or mFilter(k) Then
            h = mHead(item, k)
            Do While h > 0 And i < n
                i = i + 1
                out(i, 1) = IIf(k = 0, "", mS(k).name)
                out(i, 2) = HitAddress(h)
                If mHits(h).r1 > 0 And mHits(h).c1 > 0 Then
                    out(i, 3) = FormulaAt(k, mHits(h).r1, mHits(h).c1)
                    out(i, 4) = ValueAt(k, mHits(h).r1, mHits(h).c1)
                Else
                    out(i, 3) = "": out(i, 4) = ""
                End If
                out(i, 5) = mHits(h).note
                h = mHits(h).nxt
            Loop
        End If
    Next k
    ItemRows = out
End Function

Private Function HitAddress(ByVal h As Long) As String
    With mHits(h)
        If Len(.label) > 0 Then
            HitAddress = .label
        ElseIf .r1 > 0 And .c1 > 0 Then
            HitAddress = modProblems.ColumnLetters(.c1) & .r1
            If .r2 > .r1 Or .c2 > .c1 Then HitAddress = HitAddress & ":" & modProblems.ColumnLetters(.c2) & .r2
        ElseIf .r1 > 0 Then
            HitAddress = .r1 & ":" & .r2
        ElseIf .c1 > 0 Then
            HitAddress = modProblems.ColumnLetters(.c1) & ":" & modProblems.ColumnLetters(.c2)
        End If
    End With
End Function

Private Function InArea(ByVal k As Long, ByVal r As Long, ByVal c As Long) As Boolean
    With mS(k)
        InArea = (r >= .r0 And c >= .c0 And r < .r0 + .nr And c < .c0 + .nc)
    End With
End Function

Private Function FormulaAt(ByVal k As Long, ByVal r As Long, ByVal c As Long) As String
    If k = 0 Then Exit Function
    If Not InArea(k, r, c) Then Exit Function
    If mS(k).kind(r - mS(k).r0 + 1, c - mS(k).c0 + 1) = K_FORMULA Then
        FormulaAt = CStr(mS(k).f(r - mS(k).r0 + 1, c - mS(k).c0 + 1))
    End If
End Function

Private Function ValueAt(ByVal k As Long, ByVal r As Long, ByVal c As Long) As String
    If k = 0 Then Exit Function
    If Not InArea(k, r, c) Then Exit Function
    Dim i As Long, j As Long
    i = r - mS(k).r0 + 1: j = c - mS(k).c0 + 1
    If VarType(mS(k).v(i, j)) = VALUE_ERROR Then
        ValueAt = modProblems.ErrorText(mS(k).v(i, j))
    Else
        ValueAt = CStr(mS(k).v(i, j))
    End If
End Function

' ----------------------------------------------------------------------------
'  Tie-outs: totals that must agree if the scan is right. Shown on the summary.
'  1..n x 1..4: what, left side, right side, difference.
' ----------------------------------------------------------------------------
Public Function Reconciliation() As Variant
    If modXLEdgeHelpers.FromCell() Or Not mReady Then Exit Function
    Dim a(1 To 5, 1 To 4) As Variant, k As Long, excelCount As Double, i As Long
    For k = 1 To mSheetCount                        ' Excel's own count, not this module's
        If mFilter(k) And mS(k).nr > 0 Then
            excelCount = excelCount + Application.WorksheetFunction.CountA(AreaOf(k))
        End If
    Next k
    a(1, 1) = "Occupied cells = Excel's own count (COUNTA)"
    a(1, 2) = CountOf(C_OCCUPIED): a(1, 3) = excelCount
    a(2, 1) = "Formulas + typed cells + cells filled by arrays = occupied cells"
    a(2, 2) = CountOf(C_FORMULAS) + CountOf(C_TYPEDNUM) + CountOf(C_TYPEDTEXT) + CountOf(C_TYPEDOTHER) + CountOf(C_SPILLED)
    a(2, 3) = CountOf(C_OCCUPIED)
    a(3, 1) = "Formulas by result (error, logical, numeric, date, text) = formulas"
    a(3, 2) = CountOf(C_ERRORS) + CountOf(C_LOGICAL) + CountOf(C_NUMERIC) + CountOf(C_DATE) + CountOf(C_TEXT)
    a(3, 3) = CountOf(C_FORMULAS)
    a(4, 1) = "One-off + copied formulas = formulas"
    a(4, 2) = CountOf(C_ONEOFF) + CountOf(C_COPIED): a(4, 3) = CountOf(C_FORMULAS)
    a(5, 1) = "Used + unused inputs = typed cells"
    a(5, 2) = CountOf(C_USED) + CountOf(C_UNUSED)
    a(5, 3) = CountOf(C_TYPEDNUM) + CountOf(C_TYPEDTEXT) + CountOf(C_TYPEDOTHER)
    For i = 1 To 5
        a(i, 4) = a(i, 2) - a(i, 3)
    Next i
    Reconciliation = a
End Function

Private Function Warnings() As Collection
    Dim w As Collection, k As Long, m As Variant
    Set w = New Collection
    For Each m In mNotes
        w.Add m
    Next m
    AddWarning w, CountOf(C_HIDDEN) + CountOf(C_VERYHIDDEN), "hidden sheet"
    AddWarning w, CountOf(C_HIDDENRC), "hidden row or column"
    AddWarning w, CountOf(C_INVISIBLE), "invisible cell"
    AddWarning w, CountOf(C_ERRORS), "formula with an error"
    AddWarning w, CountOf(C_TYPEDOVER), "number typed over a formula"
    AddWarning w, CountOf(C_NAMEERR), "named item with an error"
    AddWarning w, CountOf(C_LINKS), "link to another workbook"
    AddWarning w, CountOf(C_UNLOCKED), "unlocked cell"
    If mDupNames Then w.Add "The same name is defined more than once (for the workbook and for a sheet, or for several sheets)."
    Set Warnings = w
End Function

Private Sub AddWarning(ByVal w As Collection, ByVal n As Double, ByVal what As String)
    Dim i As Long
    If n = 0 Then Exit Sub
    If n > 1 Then                                   ' plural of the first noun: "cells", "formulas with ..."
        Select Case what
            Case "hidden row or column": what = "hidden rows or columns"
            Case Else
                i = InStr(what & " ", " ")
                If what Like "hidden *" Or what Like "invisible *" Or what Like "unlocked *" Then i = Len(what) + 1
                If what Like "named item*" Then i = Len("named item") + 1
                what = Left$(what, i - 1) & "s" & Mid$(what, i)
        End Select
    End If
    w.Add Format$(n, "#,##0") & " " & what & "."
End Sub

' ----------------------------------------------------------------------------
'  Recording results
' ----------------------------------------------------------------------------
Private Sub AddHit(ByVal item As Long, ByVal sheet As Long, ByVal cells As Double, _
                   ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long, _
                   Optional ByVal note As String, Optional ByVal label As String)
    mCount(item, sheet) = mCount(item, sheet) + cells
    If mListed(item, sheet) >= MAX_LISTED Then mCut(item, sheet) = True: Exit Sub
    mHitCount = mHitCount + 1
    If mHitCount > UBound(mHits) Then ReDim Preserve mHits(1 To mHitCount * 2)
    With mHits(mHitCount)
        .item = item: .sheet = sheet
        .r1 = r1: .c1 = c1: .r2 = r2: .c2 = c2
        .note = note: .label = label
    End With
    mListed(item, sheet) = mListed(item, sheet) + 1
    If mHead(item, sheet) = 0 Then
        mHead(item, sheet) = mHitCount
    Else
        mHits(mTail(item, sheet)).nxt = mHitCount
    End If
    mTail(item, sheet) = mHitCount
End Sub

' One cell, by its position in the scanned area.
Private Sub AddCell(ByVal item As Long, ByVal k As Long, ByVal i As Long, ByVal j As Long, Optional ByVal note As String)
    Dim r As Long, c As Long
    r = mS(k).r0 + i - 1: c = mS(k).c0 + j - 1
    AddHit item, k, 1, r, c, r, c, note
End Sub

' ----------------------------------------------------------------------------
'  Step 1: read
' ----------------------------------------------------------------------------
Private Sub ReadSheetList(ByVal wb As Workbook)
    Dim k As Long, sh As Object, item As Long
    For k = 1 To mSheetCount
        Set mS(k).ws = wb.Worksheets(k)
        mS(k).name = mS(k).ws.name
        mS(k).visible = mS(k).ws.visible
        modAnalysisParse.RegisterSheet mS(k).name, k
        AddHit SheetItem(mS(k).visible), k, 1, 0, 0, 0, 0, "", mS(k).name
    Next k
    For Each sh In wb.Sheets                        ' chart sheets have no cells: listed only
        If Not TypeOf sh Is Worksheet Then
            item = SheetItem(sh.visible)
            AddHit item, 0, 1, 0, 0, 0, 0, "chart sheet: no cells to analyze", sh.name
        End If
    Next sh
End Sub

Private Function SheetItem(ByVal state As Long) As Long
    SheetItem = IIf(state = xlSheetVisible, C_VISIBLE, IIf(state = xlSheetHidden, C_HIDDEN, C_VERYHIDDEN))
End Function

Private Sub ReadTables()
    Dim k As Long, lo As ListObject, i As Long
    ReDim mTb(1 To 1)
    For k = 1 To mSheetCount
        For Each lo In mS(k).ws.ListObjects
            mTableCount = mTableCount + 1
            If mTableCount > UBound(mTb) Then ReDim Preserve mTb(1 To mTableCount * 2)
            With mTb(mTableCount)
                .sheet = k
                .r1 = lo.Range.row: .r2 = .r1 + lo.Range.Rows.count - 1
                .c1 = lo.Range.Column: .c2 = .c1 + lo.Range.Columns.count - 1
                .b1 = .r1 + IIf(lo.ShowHeaders, 1, 0)
                .b2 = .r2 - IIf(lo.ShowTotals, 1, 0)
            End With
            modAnalysisParse.RegisterTable lo.name, mTableCount
            For i = 1 To lo.ListColumns.count
                modAnalysisParse.RegisterColumn mTableCount, lo.ListColumns(i).name, i
            Next i
        Next lo
    Next k
End Sub

Private Sub ReadNames(ByVal wb As Workbook)
    Dim nm As name, r As Range, k As Long, base As String, i As Long
    Dim firstScope As Collection, seen As Long
    Set firstScope = New Collection
    ReDim mNm(1 To 1)
    For Each nm In wb.Names
        base = Mid$(nm.name, InStrRev(nm.name, "!") + 1)
        If Not (base Like "_xl*.*") Then        ' Excel's own markers, never typed by a person
            mNameCount = mNameCount + 1
            If mNameCount > UBound(mNm) Then ReDim Preserve mNm(1 To mNameCount * 2)
            With mNm(mNameCount)
                .label = nm.name
                If TypeOf nm.Parent Is Worksheet Then
                    For k = 1 To mSheetCount
                        If mS(k).name = nm.Parent.name Then .scope = k
                    Next k
                End If
                .refersTo = nm.refersTo
                .r1c1 = nm.RefersToR1C1
                Set r = Nothing
                On Error Resume Next
                If MayBeRange(.refersTo) Then Set r = nm.RefersToRange
                On Error GoTo 0
                If Not r Is Nothing Then
                    If r.Areas.count = 1 And r.Worksheet.Parent Is wb And InStr(.r1c1, "[") = 0 Then
                        For k = 1 To mSheetCount
                            If mS(k).ws Is r.Worksheet Then .sheet = k
                        Next k
                        .r1 = r.row: .c1 = r.Column
                        .r2 = .r1 + r.Rows.count - 1: .c2 = .c1 + r.Columns.count - 1
                    End If
                End If
                modAnalysisParse.RegisterName base, .scope, mNameCount
            End With
            AddHit C_NAMES, mNm(mNameCount).scope, 1, 0, 0, 0, 0, _
                   IIf(nm.visible, "", "HIDDEN NAME   ") & Left$(mNm(mNameCount).refersTo, 1000), nm.name
            If Not (base Like "Print_*" Or base = "_FilterDatabase") Then
                seen = 0
                On Error Resume Next
                seen = firstScope("k" & base)
                If seen > 0 Then mDupNames = True Else firstScope.Add 1, "k" & base
                On Error GoTo 0
            End If
        End If
    Next nm
End Sub

' RefersToRange makes Excel evaluate the name. For a LAMBDA that marks the workbook as changed, and for a
' function it could run a stranger's code. So it is asked only of plain references, and of the functions
' that dynamic range names are built with. (Quoted sheet names may hold brackets: 'Sales (2)'!$A$1.)
Private Function MayBeRange(ByVal refersTo As String) As Boolean
    Dim a As Long, b As Long, u As String
    u = UCase$(refersTo)
    a = InStr(u, "'")
    Do While a > 0
        b = InStr(a + 1, u, "'")
        If b = 0 Then Exit Do
        u = Left$(u, a - 1) & Mid$(u, b + 1)
        a = InStr(u, "'")
    Loop
    If InStr(u, "(") = 0 Then MayBeRange = True: Exit Function
    If InStr(u, "LAMBDA(") > 0 Or InStr(u, "LET(") > 0 Then Exit Function
    MayBeRange = (InStr(u, "OFFSET(") > 0 Or InStr(u, "INDEX(") > 0 Or InStr(u, "INDIRECT(") > 0)
End Function

' The area to scan: the used range, cut down to its content when it is very large
' (stray formatting can stretch a used range to a million empty rows).
Private Sub SizeSheet(ByVal k As Long)
    Dim u As Range, total As Double, k2 As Long, room As Double, lastR As Long, lastC As Long
    Set u = mS(k).ws.UsedRange
    With mS(k)
        .r0 = u.row: .c0 = u.Column
        .nr = u.Rows.count: .nc = u.Columns.count
        If Application.WorksheetFunction.CountA(u) = 0 And u.cells.CountLarge = 1 Then .nr = 0: .nc = 0: Exit Sub
        For k2 = 1 To k - 1
            total = total + CDbl(mS(k2).nr) * mS(k2).nc
        Next k2
        room = MAX_TOTAL_CELLS - total
        If room > MAX_SHEET_CELLS Then room = MAX_SHEET_CELLS
        If CDbl(.nr) * .nc > room Then
            lastR = LastFilled(u, True): lastC = LastFilled(u, False)
            If lastR = 0 Then .nr = 0: .nc = 0: Exit Sub
            .nr = lastR: .nc = lastC
        End If
        If CDbl(.nr) * .nc > room Then
            .wholeRows = .nr
            .nr = Int(room / .nc)
            mNotes.Add "NOT FULLY SCANNED: " & .name & " - only the first " & Format$(.nr, "#,##0") & " of " & _
                       Format$(.wholeRows, "#,##0") & " rows were read (size limit). Its counts are incomplete."
        End If
    End With
End Sub

' Last row (or column) of u that holds anything, found by halving with COUNTA.
Private Function LastFilled(ByVal u As Range, ByVal byRow As Boolean) As Long
    Dim lo As Long, hi As Long, m As Long, rest As Range, n As Long
    n = IIf(byRow, u.Rows.count, u.Columns.count)
    lo = 0: hi = n
    Do While lo < hi
        m = (lo + hi) \ 2
        If byRow Then
            Set rest = u.Rows(m + 1).Resize(n - m)
        Else
            Set rest = u.Columns(m + 1).Resize(, n - m)
        End If
        If Application.WorksheetFunction.CountA(rest) = 0 Then hi = m Else lo = m + 1
    Loop
    LastFilled = lo
End Function

Private Function AreaOf(ByVal k As Long) As Range
    With mS(k)
        Set AreaOf = .ws.cells(.r0, .c0).Resize(.nr, .nc)
    End With
End Function

Private Function Grid(ByVal x As Variant) As Variant
    If IsArray(x) Then Grid = x: Exit Function
    Dim g(1 To 1, 1 To 1) As Variant                ' one cell gives a plain value, not an array
    g(1, 1) = x
    Grid = g
End Function

Private Sub LoadSheet(ByVal k As Long)
    Dim a As Range, g As Variant, i As Long, j As Long, s As String, prev As String, prevPat As Long
    Dim lastErr As Long, special As Boolean, tb As Long, anyTxt As Boolean, anyErr As Boolean
    SizeSheet k
    If mS(k).nr = 0 Then Exit Sub
    Set a = AreaOf(k)
    With mS(k)
        ReDim .kind(1 To .nr, 1 To .nc)
        ReDim .pat(1 To .nr, 1 To .nc)
        ReDim .used(1 To .nr + 1, 1 To .nc + 1)
        ReDim .occ(0 To .nr, 0 To .nc)
        ReDim .txt(0 To .nr, 0 To .nc)
        ReDim .err(0 To .nr, 0 To .nc)
        .f = Grid(a.Formula2)
        On Error Resume Next                        ' .Value fails on a date format with an impossible date
        .v = Grid(a.value)
        If Err.Number <> 0 Then Err.Clear: .v = Grid(a.Value2)
        On Error GoTo 0
        g = Grid(a.Formula2R1C1)
    End With
    special = HasArrays(a)

    ' Array formulas first, so the cells they fill are known before anything is classified.
    If special Then MarkArrays k, a

    With mS(k)
        For j = 1 To .nc
            prev = "": prevPat = 0
            For i = 1 To .nr
                s = g(i, j)
                If .kind(i, j) = K_FILLED Then
                    ' nothing to read: the formula is in another cell
                ElseIf IsEmpty(.v(i, j)) And Len(s) = 0 Then
                    ' blank
                ElseIf Left$(s, 1) = "=" And IsRealFormula(k, i, j, s) Then
                    .kind(i, j) = K_FORMULA
                    If s <> prev Or prevPat = 0 Then
                        tb = 0
                        If mTableCount > 0 Then tb = TableAt(k, .r0 + i - 1, .c0 + j - 1)
                        prevPat = PatternOf(k, s, tb)
                        prev = s
                    End If
                    .pat(i, j) = prevPat
                    mPat(prevPat).count = mPat(prevPat).count + 1
                Else
                    Select Case VarType(.v(i, j))
                        Case vbString: .kind(i, j) = K_TEXT
                        Case vbBoolean, VALUE_ERROR: .kind(i, j) = K_OTHER
                        Case Else: .kind(i, j) = K_NUMBER
                    End Select
                End If
            Next i
        Next j
        ' Running totals (each cell = everything above and to the left of it)
        For j = 1 To .nc
            For i = 1 To .nr
                .occ(i, j) = .occ(i - 1, j) + .occ(i, j - 1) - .occ(i - 1, j - 1) + IIf1(.kind(i, j) <> K_BLANK)
                .txt(i, j) = .txt(i - 1, j) + .txt(i, j - 1) - .txt(i - 1, j - 1) + IIf1(VarType(.v(i, j)) = vbString)
                .err(i, j) = .err(i - 1, j) + .err(i, j - 1) - .err(i - 1, j - 1) + IIf1(VarType(.v(i, j)) = VALUE_ERROR)
            Next i
        Next j
    End With
    ReadHidden k
    WalkTimes k, 1, 1, mS(k).nr, mS(k).nc
End Sub

' Excel hands VBA a Date for a cell formatted as a date, but a plain number for one formatted as a
' time only. Turn those into Dates too, so "date or time" means what it says.
Private Sub WalkTimes(ByVal k As Long, ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long)
    Dim nf As Variant, i As Long, j As Long, i3 As Long, j3 As Long, i4 As Long, j4 As Long
    If Not Filled(k, i1, j1, i2, j2) Then Exit Sub
    nf = Block(k, i1, j1, i2, j2).NumberFormat
    If IsNull(nf) Then
        If i1 = i2 And j1 = j2 Then Exit Sub
        Halve i1, j1, i2, j2, i3, j3, i4, j4
        WalkTimes k, i1, j1, i3, j3
        WalkTimes k, i4, j4, i2, j2
    ElseIf IsTimeFormat(CStr(nf)) Then
        For j = j1 To j2
            For i = i1 To i2
                If VarType(mS(k).v(i, j)) = vbDouble Then
                    If mS(k).v(i, j) >= 0 And mS(k).v(i, j) < 1 Then mS(k).v(i, j) = CDate(mS(k).v(i, j))
                End If
            Next i
        Next j
    End If
End Sub

' h:mm, mm:ss, h AM/PM ... ignoring text in quotes and the [Red] kind of bracket.
Private Function IsTimeFormat(ByVal nf As String) As Boolean
    Dim a As Long, b As Long
    a = InStr(nf, ";")
    If a > 0 Then nf = Left$(nf, a - 1)
    Do
        a = InStr(nf, """")
        If a = 0 Then Exit Do
        b = InStr(a + 1, nf, """")
        If b = 0 Then Exit Do
        nf = Left$(nf, a - 1) & Mid$(nf, b + 1)
    Loop
    nf = LCase$(nf)
    IsTimeFormat = (nf Like "*h*:*m*" Or nf Like "*m*:*s*" Or nf Like "*h*am/pm*")
End Function

Private Function IIf1(ByVal b As Boolean) As Long
    If b Then IIf1 = 1
End Function

' A cell can hold TEXT that starts with "=" (typed into a Text-formatted cell). Its value is
' the same text; only then is it worth asking Excel.
Private Function IsRealFormula(ByVal k As Long, ByVal i As Long, ByVal j As Long, ByVal s As String) As Boolean
    IsRealFormula = True
    If VarType(mS(k).v(i, j)) = vbString Then
        If mS(k).v(i, j) = mS(k).f(i, j) Then
            IsRealFormula = mS(k).ws.cells(mS(k).r0 + i - 1, mS(k).c0 + j - 1).HasFormula
        End If
    End If
End Function

' These three answer True, False, or Null for "some of them"; only a plain False means none.
Private Function HasArrays(ByVal a As Range) As Boolean
    HasArrays = NotPlainFalse(a.HasArray) Or NotPlainFalse(a.HasSpill) Or SavedAsArray(a)
End Function

Private Function NotPlainFalse(ByVal x As Variant) As Boolean
    If IsNull(x) Then NotPlainFalse = True Else NotPlainFalse = CBool(x)
End Function

Private Function SavedAsArray(ByVal a As Object) As Boolean    ' late bound: older Excel has no such property
    On Error Resume Next
    SavedAsArray = NotPlainFalse(a.SavedAsArray)
End Function

Private Sub MarkArrays(ByVal k As Long, ByVal a As Range)
    Dim i As Long, j As Long, c As Range, b As Range, cells As Double, what As String, t As Long
    For j = 1 To mS(k).nc
        For i = 1 To mS(k).nr
            If mS(k).kind(i, j) = K_BLANK Then
                If Left$(mS(k).f(i, j), 1) = "=" Then
                    Set c = a.cells(i, j)
                    If c.HasSpill Then
                        Set b = c.SpillingToRange
                        cells = b.cells.CountLarge
                        FillBlock k, b, i, j, ARR_SPILL
                        AddCell C_ARR_SPILL, k, i, j, "spills into " & b.Address(False, False)
                        If cells > 1 Then AddFilled k, b, cells - 1, "spilled from " & c.Address(False, False)
                    ElseIf c.HasArray Then
                        Set b = c.CurrentArray
                        what = "{array formula}": t = ARR_OLD
                        If UCase$(Left$(mS(k).f(i, j), 7)) = "=TABLE(" Then
                            ' A What-If data table. Excel's "array" here includes the row and column of inputs
                            ' around the results; only the results, from this cell on, are filled by it.
                            what = "data table": t = ARR_DATATABLE
                            Set b = c.Resize(b.row + b.Rows.count - c.row, b.Column + b.Columns.count - c.Column)
                        End If
                        cells = b.cells.CountLarge
                        FillBlock k, b, i, j, t
                        AddCell C_ARR_OLD, k, i, j, what & " in " & b.Address(False, False)
                        If cells > 1 Then AddFilled k, b, cells - 1, "filled by the " & what & " in " & c.Address(False, False)
                    ElseIf SavedAsArray(c) Then
                        AddCell C_ARR_ONE, k, i, j, "works on arrays, returns one cell"
                    End If
                End If
            End If
        Next i
    Next j
End Sub

Private Sub AddFilled(ByVal k As Long, ByVal b As Range, ByVal cells As Double, ByVal note As String)
    AddHit C_SPILLED, k, cells, b.row, b.Column, b.row + b.Rows.count - 1, b.Column + b.Columns.count - 1, _
           Format$(cells, "#,##0") & " cell" & IIf(cells = 1, "", "s") & " " & note
End Sub

' Marks every cell of the block except the one holding the formula, and remembers the block for A1# references.
Private Sub FillBlock(ByVal k As Long, ByVal b As Range, ByVal ai As Long, ByVal aj As Long, ByVal what As Long)
    Dim i As Long, j As Long, i1 As Long, j1 As Long, i2 As Long, j2 As Long
    i1 = b.row - mS(k).r0 + 1: j1 = b.Column - mS(k).c0 + 1
    i2 = i1 + b.Rows.count - 1: j2 = j1 + b.Columns.count - 1
    mBlockCount = mBlockCount + 1
    If mBlockCount > UBound(mBlock, 2) Then ReDim Preserve mBlock(1 To 6, 1 To mBlockCount * 2)
    mBlock(1, mBlockCount) = b.row: mBlock(2, mBlockCount) = b.Column
    mBlock(3, mBlockCount) = b.row + b.Rows.count - 1: mBlock(4, mBlockCount) = b.Column + b.Columns.count - 1
    mBlock(5, mBlockCount) = k: mBlock(6, mBlockCount) = what
    mSpills.Add mBlockCount, k & "|" & b.row & "|" & b.Column
    If i2 > mS(k).nr Then i2 = mS(k).nr
    If j2 > mS(k).nc Then j2 = mS(k).nc
    For j = j1 To j2
        For i = i1 To i2
            If i <> ai Or j <> aj Then mS(k).kind(i, j) = K_FILLED
        Next i
    Next j
End Sub

Private Function TableAt(ByVal k As Long, ByVal r As Long, ByVal c As Long) As Long
    Dim t As Long
    For t = 1 To mTableCount
        If mTb(t).sheet = k Then
            If r >= mTb(t).r1 And r <= mTb(t).r2 And c >= mTb(t).c1 And c <= mTb(t).c2 Then TableAt = t: Exit Function
        End If
    Next t
End Function

' Hidden rows and columns, by asking about halves: RowHeight is 0 when hidden and Null when mixed.
Private Sub ReadHidden(ByVal k As Long)
    Dim i As Long, first As Long
    With mS(k)
        ReDim .hidR(0 To .nr)
        ReDim .hidC(0 To .nc)
        FindHidden k, True, 1, .nr
        FindHidden k, False, 1, .nc
        For i = 1 To .nr
            If .hidR(i) = 1 And .hidR(i - 1) = 0 Then first = i
            If .hidR(i) = 1 Then
                If i = .nr Then
                    AddHit C_HIDDENRC, k, i - first + 1, .r0 + first - 1, 0, .r0 + i - 1, 0
                ElseIf .hidR(i + 1) = 0 Then
                    AddHit C_HIDDENRC, k, i - first + 1, .r0 + first - 1, 0, .r0 + i - 1, 0
                End If
            End If
        Next i
        For i = 1 To .nc
            If .hidC(i) = 1 And .hidC(i - 1) = 0 Then first = i
            If .hidC(i) = 1 Then
                If i = .nc Then
                    AddHit C_HIDDENRC, k, i - first + 1, 0, .c0 + first - 1, 0, .c0 + i - 1
                ElseIf .hidC(i + 1) = 0 Then
                    AddHit C_HIDDENRC, k, i - first + 1, 0, .c0 + first - 1, 0, .c0 + i - 1
                End If
            End If
        Next i
        For i = 1 To .nr: .hidR(i) = .hidR(i) + .hidR(i - 1): Next i
        For i = 1 To .nc: .hidC(i) = .hidC(i) + .hidC(i - 1): Next i
    End With
End Sub

Private Sub FindHidden(ByVal k As Long, ByVal byRow As Boolean, ByVal a As Long, ByVal b As Long)
    Dim size As Variant, m As Long, i As Long
    With mS(k)
        If byRow Then
            size = .ws.Range(.ws.cells(.r0 + a - 1, 1), .ws.cells(.r0 + b - 1, 1)).RowHeight
        Else
            size = .ws.Range(.ws.cells(1, .c0 + a - 1), .ws.cells(1, .c0 + b - 1)).ColumnWidth
        End If
        If Not IsNull(size) Then
            If size = 0 Then
                For i = a To b
                    If byRow Then .hidR(i) = 1 Else .hidC(i) = 1
                Next i
            End If
        ElseIf b > a Then
            m = (a + b) \ 2
            FindHidden k, byRow, a, m
            FindHidden k, byRow, m + 1, b
        End If
    End With
End Sub

' ----------------------------------------------------------------------------
'  Distinct formulas: a small hash table (formula text -> number), per sheet.
' ----------------------------------------------------------------------------
Private Function PatternOf(ByVal k As Long, ByVal s As String, ByVal ownTable As Long) As Long
    Dim h As Long, slot As Long, size As Long, id As Long
    size = UBound(mHash) + 1
    h = HashOf(s, k)
    slot = h Mod size
    Do While mHash(slot) <> 0
        id = mHash(slot)
        If mPat(id).sheet = k Then
            If mPat(id).text = s Then PatternOf = id: Exit Function
        End If
        slot = slot + 1
        If slot = size Then slot = 0
    Loop
    mPatCount = mPatCount + 1
    If mPatCount > UBound(mPat) Then ReDim Preserve mPat(1 To mPatCount * 2)
    mPat(mPatCount).text = s
    mPat(mPatCount).sheet = k
    modAnalysisParse.ParseFormula s, k, ownTable, mPat(mPatCount).p
    mHash(slot) = mPatCount
    If mPatCount * 2 > size Then GrowHash size * 4
    PatternOf = mPatCount
End Function

Private Sub GrowHash(ByVal size As Long)
    Dim id As Long, slot As Long
    ReDim mHash(0 To size - 1)
    For id = 1 To mPatCount
        slot = HashOf(mPat(id).text, mPat(id).sheet) Mod size
        Do While mHash(slot) <> 0
            slot = slot + 1
            If slot = size Then slot = 0
        Loop
        mHash(slot) = id
    Next id
End Sub

Private Function HashOf(ByVal s As String, ByVal k As Long) As Long
    Dim b() As Byte, i As Long, h As Long, stepBy As Long
    b = s
    h = k * 7 + Len(s)
    stepBy = 2 * (1 + Len(s) \ 200)                 ' long formulas: sample about 200 characters
    For i = 0 To UBound(b) Step stepBy
        h = (h And &H3FFFFFF) * 31 + b(i)
    Next i
    HashOf = h And &H7FFFFFFF
End Function

' ----------------------------------------------------------------------------
'  Step 2: every formula
' ----------------------------------------------------------------------------
Private Sub CheckFormulas(ByVal k As Long)
    Dim i As Long, j As Long, id As Long, q As Long
    Dim hasBlank As Boolean, hasText As Boolean, hasErr As Boolean, hidden As Boolean, isErr As Boolean
    Dim seen() As Boolean
    If mS(k).nr = 0 Then Exit Sub
    ReDim seen(0 To mPatCount)
    For q = 1 To mBlockCount                        ' a data table uses the inputs along its top and left edge
        If mBlock(5, q) = k And mBlock(6, q) = ARR_DATATABLE Then
            UseArea k, mBlock(1, q) - 1, mBlock(2, q) - 1, mBlock(1, q) - 1, mBlock(4, q), True, k, hasBlank, hasText, hasErr, hidden
            UseArea k, mBlock(1, q), mBlock(2, q) - 1, mBlock(3, q), mBlock(2, q) - 1, True, k, hasBlank, hasText, hasErr, hidden
        End If
    Next q
    For i = 1 To mS(k).nr
        For j = 1 To mS(k).nc
            If mS(k).kind(i, j) = K_FORMULA Then
                id = mS(k).pat(i, j)
                AddCell C_FORMULAS, k, i, j
                isErr = False
                Select Case VarType(mS(k).v(i, j))
                    Case VALUE_ERROR: isErr = True
                    Case vbBoolean: AddCell C_LOGICAL, k, i, j
                    Case vbDate: AddCell C_DATE, k, i, j
                    Case vbDouble, vbCurrency, vbLong, vbInteger, vbSingle, vbDecimal: AddCell C_NUMERIC, k, i, j
                    Case Else: AddCell C_TEXT, k, i, j
                End Select

                hasBlank = False: hasText = False: hasErr = False: hidden = False
                For q = 1 To mPat(id).p.nRefs
                    UseRef mPat(id).p.refs(q), k, mS(k).r0 + i - 1, mS(k).c0 + j - 1, hasBlank, hasText, hasErr, hidden
                Next q
                If isErr Then
                    AddCell C_ERRORS, k, i, j, IIf(hasErr, "passed on from a cell it uses", "STARTS HERE")
                    If Not hasErr Then AddCell C_ERR_START, k, i, j
                End If
                If hasBlank Then AddCell C_REFBLANK, k, i, j
                If hasText Then AddCell C_REFTEXT, k, i, j
                If hidden Then AddCell C_REFHIDDEN, k, i, j

                With mPat(id).p
                    If .hasNumber Then AddCell C_NUMCONST, k, i, j
                    If Len(.unusual) > 0 Then AddCell C_NUMCONST_X, k, i, j, .unusual
                    If .hasText Then AddCell C_TXTCONST, k, i, j
                    If .ifDepth > 1 Then AddCell C_NESTEDIF, k, i, j, .ifDepth & " levels"
                    If Not .hasRef Then AddCell C_NOREF, k, i, j
                    If Len(.external) > 0 Then AddCell C_REFEXT, k, i, j, "reads " & .external
                    If .sign = "+" Then AddCell C_PLUS, k, i, j
                    If .sign = "-" Then AddCell C_MINUS, k, i, j
                End With
                If mPat(id).count = 1 Then
                    AddCell C_ONEOFF, k, i, j
                Else
                    AddCell C_COPIED, k, i, j, "same formula in " & Format$(mPat(id).count, "#,##0") & " cells"
                End If
                If Not seen(id) Then
                    seen(id) = True
                    AddCell C_DISTINCT, k, i, j, "used in " & Format$(mPat(id).count, "#,##0") & " cell" & IIf(mPat(id).count = 1, "", "s")
                End If
                If id <> 0 Then CheckNeighbours k, i, j, id, C_INCONSISTENT
            ElseIf mS(k).kind(i, j) = K_NUMBER Then
                CheckNeighbours k, i, j, 0, C_TYPEDOVER
            End If
        Next j
    Next i
End Sub

' The cells on both sides (left and right, or above and below) hold the same formula and this one does not.
Private Sub CheckNeighbours(ByVal k As Long, ByVal i As Long, ByVal j As Long, ByVal id As Long, ByVal item As Long)
    Dim a As Long, what As String
    what = IIf(item = C_TYPEDOVER, "a typed number; the cells ", "differs from the formulas ")
    With mS(k)
        If j > 1 And j < .nc Then
            a = .pat(i, j - 1)
            If a > 0 And a <> id And a = .pat(i, j + 1) Then
                AddCell item, k, i, j, what & "left and right" & IIf(item = C_TYPEDOVER, " hold a formula", " of it")
                Exit Sub
            End If
        End If
        If i > 1 And i < .nr Then
            a = .pat(i - 1, j)
            If a > 0 And a <> id And a = .pat(i + 1, j) Then
                AddCell item, k, i, j, what & "above and below" & IIf(item = C_TYPEDOVER, " hold a formula", " it")
            End If
        End If
    End With
End Sub

' Turns one reference into cells: marks them as used and answers the questions about them.
' r, c: the cell holding the formula.
Private Sub UseRef(ByRef ref As TRef, ByVal k As Long, ByVal r As Long, ByVal c As Long, _
                   ByRef hasBlank As Boolean, ByRef hasText As Boolean, ByRef hasErr As Boolean, ByRef hidden As Boolean)
    Dim r1 As Long, c1 As Long, r2 As Long, c2 As Long, t As Long, b As Long
    Select Case ref.kind
        Case REF_RANGE, REF_SPILL
            r1 = ref.r1 + IIf1(ref.r1Rel) * r: r2 = ref.r2 + IIf1(ref.r2Rel) * r
            c1 = ref.c1 + IIf1(ref.c1Rel) * c: c2 = ref.c2 + IIf1(ref.c2Rel) * c
            If ref.sheetA = 0 Then
                t = k
            Else
                t = ref.sheetA
            End If
            If ref.kind = REF_SPILL Then
                b = BlockAt(t, r1, c1)
                If b > 0 Then r1 = mBlock(1, b): c1 = mBlock(2, b): r2 = mBlock(3, b): c2 = mBlock(4, b)
            End If
            If r1 > r2 Then b = r1: r1 = r2: r2 = b
            If c1 > c2 Then b = c1: c1 = c2: c2 = b
            UseArea t, r1, c1, r2, c2, ref.whole, k, hasBlank, hasText, hasErr, hidden
            For t = t + 1 To ref.sheetB                     ' Sheet1:Sheet3!A1 (sheetB is 0 otherwise)
                UseArea t, r1, c1, r2, c2, ref.whole, k, hasBlank, hasText, hasErr, hidden
            Next t
        Case REF_NAME
            If mNm(ref.item).sheet > 0 Then
                With mNm(ref.item)
                    UseArea .sheet, .r1, .c1, .r2, .c2, (.r2 - .r1 > 1000000 Or .c2 - .c1 > 16000), k, hasBlank, hasText, hasErr, hidden
                End With
            Else
                UseName ref.item, k, r, c
            End If
        Case REF_TABLE
            With mTb(ref.item)
                c1 = .c1: c2 = .c2
                If ref.c1 > 0 Then c1 = .c1 + ref.c1 - 1: c2 = .c1 + ref.c2 - 1
                If c1 > c2 Then b = c1: c1 = c2: c2 = b
                Select Case ref.part
                    Case PART_ALL: r1 = .r1: r2 = .r2
                    Case PART_THISROW: r1 = r: r2 = r
                    Case PART_HEADERS: r1 = .r1: r2 = .r1
                    Case PART_TOTALS: r1 = .r2: r2 = .r2
                    Case Else: r1 = .b1: r2 = .b2
                End Select
                UseArea .sheet, r1, c1, r2, c2, False, k, hasBlank, hasText, hasErr, hidden
            End With
    End Select
End Sub

Private Function BlockAt(ByVal k As Long, ByVal r As Long, ByVal c As Long) As Long
    On Error Resume Next                                    ' absent = 0
    BlockAt = mSpills(k & "|" & r & "|" & c)
End Function

' A name that is a formula (or a LAMBDA): mark the cells ITS definition uses. A definition with
' only fixed references is marked once; one with relative references, once per formula.
Private Function UseName(ByVal n As Long, ByVal k As Long, ByVal r As Long, ByVal c As Long) As Boolean
    Dim q As Long, d1 As Boolean, d2 As Boolean, d3 As Boolean, d4 As Boolean, relative As Boolean
    If mNm(n).done Or mNm(n).busy Then Exit Function
    If Not mNm(n).parsed Then
        modAnalysisParse.ParseFormula mNm(n).r1c1, IIf(mNm(n).scope > 0, mNm(n).scope, k), 0, mNm(n).p
        mNm(n).parsed = True
    End If
    mNm(n).busy = True
    For q = 1 To mNm(n).p.nRefs
        With mNm(n).p.refs(q)
            If .kind = REF_NAME Then
                If mNm(.item).sheet = 0 Then
                    If UseName(.item, k, r, c) Then relative = True
                Else
                    UseRef mNm(n).p.refs(q), k, r, c, d1, d2, d3, d4
                End If
            Else
                If .r1Rel Or .c1Rel Or .r2Rel Or .c2Rel Then relative = True
                UseRef mNm(n).p.refs(q), k, r, c, d1, d2, d3, d4
            End If
        End With
    Next q
    mNm(n).busy = False
    mNm(n).done = Not relative
    UseName = relative
End Function

Private Sub UseArea(ByVal t As Long, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long, _
                    ByVal whole As Boolean, ByVal fromSheet As Long, _
                    ByRef hasBlank As Boolean, ByRef hasText As Boolean, ByRef hasErr As Boolean, ByRef hidden As Boolean)
    Dim i1 As Long, j1 As Long, i2 As Long, j2 As Long, cut As Boolean
    If t < 1 Or t > mSheetCount Then Exit Sub
    ' A hidden sheet's formulas using their own sheet are not worth a flag.
    If mS(t).visible <> xlSheetVisible And t <> fromSheet Then hidden = True
    With mS(t)
        i1 = r1 - .r0 + 1: i2 = r2 - .r0 + 1: j1 = c1 - .c0 + 1: j2 = c2 - .c0 + 1
        If i1 < 1 Then i1 = 1: cut = True
        If j1 < 1 Then j1 = 1: cut = True
        If i2 > .nr Then i2 = .nr: cut = True
        If j2 > .nc Then j2 = .nc: cut = True
        ' Outside the used range every cell is blank. A:A always reaches there, so it does not count.
        If cut And Not whole Then hasBlank = True
        If i1 > i2 Or j1 > j2 Then Exit Sub
        .used(i1, j1) = .used(i1, j1) + 1
        .used(i2 + 1, j1) = .used(i2 + 1, j1) - 1
        .used(i1, j2 + 1) = .used(i1, j2 + 1) - 1
        .used(i2 + 1, j2 + 1) = .used(i2 + 1, j2 + 1) + 1
        If Not hasBlank And Not whole Then
            If .occ(i2, j2) - .occ(i1 - 1, j2) - .occ(i2, j1 - 1) + .occ(i1 - 1, j1 - 1) < _
               CDbl(i2 - i1 + 1) * (j2 - j1 + 1) Then hasBlank = True
        End If
        If Not hasText Then hasText = (.txt(i2, j2) - .txt(i1 - 1, j2) - .txt(i2, j1 - 1) + .txt(i1 - 1, j1 - 1) > 0)
        If Not hasErr Then hasErr = (.err(i2, j2) - .err(i1 - 1, j2) - .err(i2, j1 - 1) + .err(i1 - 1, j1 - 1) > 0)
        If Not hidden Then hidden = (.hidR(i2) > .hidR(i1 - 1) Or .hidC(j2) > .hidC(j1 - 1))
    End With
End Sub

' ----------------------------------------------------------------------------
'  Step 3: every cell
' ----------------------------------------------------------------------------
Private Sub CheckCells(ByVal k As Long)
    Dim i As Long, j As Long, what As Byte, usedHere As Boolean, blanks As Double, full As Double
    With mS(k)
        If .nr = 0 Then Exit Sub
        For j = 1 To .nc                                    ' corners -> how often each cell is used
            For i = 2 To .nr
                .used(i, j) = .used(i, j) + .used(i - 1, j)
            Next i
        Next j
        For j = 2 To .nc
            For i = 1 To .nr
                .used(i, j) = .used(i, j) + .used(i, j - 1)
            Next i
        Next j
    End With
    For i = 1 To mS(k).nr
        For j = 1 To mS(k).nc
            what = mS(k).kind(i, j)
            usedHere = (mS(k).used(i, j) > 0)
            If usedHere Then AddCell C_DEPENDENTS, k, i, j
            Select Case what
                Case K_BLANK
                    blanks = blanks + 1
                    If usedHere Then AddCell C_BLANKREF, k, i, j
                Case K_NUMBER, K_TEXT, K_OTHER
                    AddCell IIf(what = K_NUMBER, C_TYPEDNUM, IIf(what = K_TEXT, C_TYPEDTEXT, C_TYPEDOTHER)), k, i, j
                    AddCell IIf(usedHere, C_USED, C_UNUSED), k, i, j
            End Select
            If what <> K_BLANK Then
                full = full + 1
                If VarType(mS(k).v(i, j)) = vbString Then
                    If what = K_TEXT And Left$(mS(k).v(i, j), 1) = "=" Then
                        AddCell C_ASTEXT, k, i, j, "text that looks like a formula; it is not calculated"
                    ElseIf what <> K_FILLED Then
                        If modProblems.LooksNumeric(CStr(mS(k).v(i, j))) Then AddCell C_TEXTNUM, k, i, j, IIf(what = K_FORMULA, "result of a formula", "")
                    End If
                End If
            End If
        Next j
    Next i
    mCount(C_BLANK, k) = blanks
    mCount(C_OCCUPIED, k) = full
End Sub

' ----------------------------------------------------------------------------
'  Step 4: formats. Asking Excel about each cell is slow; asking about a block is
'  as quick as asking about one cell, and a mixed block answers Null. So: ask about
'  the whole sheet, and split only the blocks that are mixed.
' ----------------------------------------------------------------------------
Private Sub CheckFormats(ByVal k As Long)
    If mS(k).nr = 0 Then Exit Sub
    WalkNumberFormat k, 1, 1, mS(k).nr, mS(k).nc
    WalkColours k, 1, 1, mS(k).nr, mS(k).nc
    WalkLocked k, 1, 1, mS(k).nr, mS(k).nc
    WalkMerged k, 1, 1, mS(k).nr, mS(k).nc
End Sub

Private Function Block(ByVal k As Long, ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long) As Range
    Set Block = mS(k).ws.cells(mS(k).r0 + i1 - 1, mS(k).c0 + j1 - 1).Resize(i2 - i1 + 1, j2 - j1 + 1)
End Function

Private Function Filled(ByVal k As Long, ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long) As Boolean
    With mS(k)
        Filled = (.occ(i2, j2) - .occ(i1 - 1, j2) - .occ(i2, j1 - 1) + .occ(i1 - 1, j1 - 1) > 0)
    End With
End Function

' Splits along columns first: formats usually run down a column.
Private Sub Halve(ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long, _
                  ByRef i3 As Long, ByRef j3 As Long, ByRef i4 As Long, ByRef j4 As Long)
    If j2 > j1 Then
        i3 = i2: j3 = (j1 + j2) \ 2: i4 = i1: j4 = j3 + 1
    Else
        i3 = (i1 + i2) \ 2: j3 = j2: i4 = i3 + 1: j4 = j1
    End If
End Sub

Private Sub WalkNumberFormat(ByVal k As Long, ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long)
    Dim nf As Variant, i As Long, j As Long, i3 As Long, j3 As Long, i4 As Long, j4 As Long
    If Not Filled(k, i1, j1, i2, j2) Then Exit Sub
    nf = Block(k, i1, j1, i2, j2).NumberFormat
    If IsNull(nf) Then
        If i1 = i2 And j1 = j2 Then Exit Sub
        Halve i1, j1, i2, j2, i3, j3, i4, j4
        WalkNumberFormat k, i1, j1, i3, j3
        WalkNumberFormat k, i4, j4, i2, j2
    ElseIf nf = "@" Then
        For i = i1 To i2
            For j = j1 To j2
                If mS(k).kind(i, j) = K_FORMULA Then AddCell C_ASTEXT, k, i, j, "works now, but turns into text the next time it is edited (Text format)"
            Next j
        Next i
    ElseIf Replace(nf, " ", "") = ";;;" Then
        For i = i1 To i2
            For j = j1 To j2
                If mS(k).kind(i, j) <> K_BLANK Then AddCell C_INVISIBLE, k, i, j, "number format ;;; shows nothing"
            Next j
        Next i
    End If
End Sub

Private Sub WalkColours(ByVal k As Long, ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long)
    Dim b As Range, fc As Variant, ic As Variant, mixed As Boolean, i As Long, j As Long
    Dim i3 As Long, j3 As Long, i4 As Long, j4 As Long
    If Not Filled(k, i1, j1, i2, j2) Then Exit Sub
    Set b = Block(k, i1, j1, i2, j2)
    fc = b.Font.Color
    ' A mixed fill answers Color = 0 (black), not Null; ColorIndex tells the two apart.
    ic = b.Interior.Color
    mixed = IsNull(fc) Or IsNull(ic)
    If Not mixed Then If ic = 0 Then mixed = IsNull(b.Interior.ColorIndex) Or (i1 < i2 Or j1 < j2)
    If mixed Then
        If i1 = i2 And j1 = j2 Then Exit Sub
        Halve i1, j1, i2, j2, i3, j3, i4, j4
        WalkColours k, i1, j1, i3, j3
        WalkColours k, i4, j4, i2, j2
    ElseIf fc = ic Then
        For i = i1 To i2
            For j = j1 To j2
                If mS(k).kind(i, j) <> K_BLANK Then
                    ' What is on screen decides: a table style or a conditional format may add a fill.
                    With b.cells(i - i1 + 1, j - j1 + 1)
                        If .DisplayFormat.Font.Color = .DisplayFormat.Interior.Color And Replace(.NumberFormat, " ", "") <> ";;;" Then
                            AddCell C_INVISIBLE, k, i, j, "text is the same color as the background"
                        End If
                    End With
                End If
            Next j
        Next i
    End If
End Sub

Private Sub WalkLocked(ByVal k As Long, ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long)
    Dim x As Variant, i3 As Long, j3 As Long, i4 As Long, j4 As Long, r1 As Long, c1 As Long, r2 As Long, c2 As Long
    x = Block(k, i1, j1, i2, j2).Locked
    If IsNull(x) Then
        If i1 = i2 And j1 = j2 Then Exit Sub
        Halve i1, j1, i2, j2, i3, j3, i4, j4
        WalkLocked k, i1, j1, i3, j3
        WalkLocked k, i4, j4, i2, j2
    ElseIf Not x Then
        r1 = mS(k).r0 + i1 - 1: c1 = mS(k).c0 + j1 - 1: r2 = mS(k).r0 + i2 - 1: c2 = mS(k).c0 + j2 - 1
        If mTail(C_UNLOCKED, k) > 0 Then                    ' join it to the block just above
            With mHits(mTail(C_UNLOCKED, k))
                If .c1 = c1 And .c2 = c2 And .r2 = r1 - 1 Then
                    .r2 = r2
                    mCount(C_UNLOCKED, k) = mCount(C_UNLOCKED, k) + CDbl(r2 - r1 + 1) * (c2 - c1 + 1)
                    Exit Sub
                End If
            End With
        End If
        AddHit C_UNLOCKED, k, CDbl(r2 - r1 + 1) * (c2 - c1 + 1), r1, c1, r2, c2
    End If
End Sub

Private Sub WalkMerged(ByVal k As Long, ByVal i1 As Long, ByVal j1 As Long, ByVal i2 As Long, ByVal j2 As Long)
    Dim b As Range, x As Variant, m As Range, i3 As Long, j3 As Long, i4 As Long, j4 As Long
    Set b = Block(k, i1, j1, i2, j2)
    x = b.MergeCells
    If Not IsNull(x) Then If Not x Then Exit Sub
    If i1 = i2 And j1 = j2 Then
        Set m = b.MergeArea
        If m.row = b.row And m.Column = b.Column Then       ' report each merged area once, at its first cell
            AddHit C_MERGED, k, 1, m.row, m.Column, m.row + m.Rows.count - 1, m.Column + m.Columns.count - 1
        End If
        Exit Sub
    End If
    Halve i1, j1, i2, j2, i3, j3, i4, j4
    WalkMerged k, i1, j1, i3, j3
    WalkMerged k, i4, j4, i2, j2
End Sub

' ----------------------------------------------------------------------------
'  Step 5: comments, validation, conditional formatting
' ----------------------------------------------------------------------------
Private Sub CheckObjects(ByVal k As Long)
    Dim ws As Worksheet, c As Comment, t As Object, a As Range, found As Range, note As String
    Set ws = mS(k).ws
    For Each c In ws.Comments
        AddHit C_COMMENTS, k, 1, c.Parent.row, c.Parent.Column, c.Parent.row, c.Parent.Column, Left$("Note: " & c.text, 1000)
    Next c
    On Error Resume Next                                    ' Excel versions without threaded comments
    For Each t In ws.CommentsThreaded
        AddHit C_COMMENTS, k, 1, t.Parent.row, t.Parent.Column, t.Parent.row, t.Parent.Column, _
               Left$("Comment (" & t.Replies.count & " replies): " & t.text, 1000)
    Next t
    Err.Clear
    If ws.ProtectContents Then
        ' SpecialCells does not work on a protected sheet, and this tool never unprotects one.
        mNotes.Add "NOT CHECKED: " & mS(k).name & " is protected, so validation and conditional formatting could not be read."
        Exit Sub
    End If
    Set found = Nothing
    Set found = ws.cells.SpecialCells(xlCellTypeAllValidation)
    If Not found Is Nothing Then
        For Each a In found.Areas
            note = "": note = ValidationText(a.cells(1, 1))
            AddHit C_VALIDATION, k, a.cells.CountLarge, a.row, a.Column, a.row + a.Rows.count - 1, a.Column + a.Columns.count - 1, note
        Next a
    End If
    Set found = Nothing
    Set found = ws.cells.SpecialCells(xlCellTypeAllFormatConditions)
    If Not found Is Nothing Then
        For Each a In found.Areas
            note = "": note = a.cells(1, 1).FormatConditions.count & " rule(s) on its first cell"
            AddHit C_CONDFORMAT, k, a.cells.CountLarge, a.row, a.Column, a.row + a.Rows.count - 1, a.Column + a.Columns.count - 1, note
        Next a
    End If
    On Error GoTo 0
End Sub

Private Function ValidationText(ByVal c As Range) As String
    Dim kinds As Variant
    kinds = Array("Any value", "Whole number", "Decimal", "List", "Date", "Time", "Text length", "Custom")
    On Error Resume Next
    ValidationText = kinds(c.Validation.Type)
    ValidationText = ValidationText & ": " & c.Validation.Formula1
    If c.Validation.Operator <= 2 And Len(c.Validation.Formula2) > 0 Then ValidationText = ValidationText & " to " & c.Validation.Formula2
    ValidationText = Left$(ValidationText, 1000)
End Function

' ----------------------------------------------------------------------------
'  Step 6: names and the workbook itself
' ----------------------------------------------------------------------------
' Flagged: #REF! or another error typed in the definition, or a name for one cell that shows an
' error. NOT flagged: a LAMBDA or LET that contains #NUM! etc.: those return it on purpose. (#REF!
' is always a fault, wherever it is.) Names are read, never evaluated: evaluating a stranger's
' workbook could run its code.
Private Sub CheckNames()
    Dim n As Long, why As String, u As String, i As Long, j As Long
    For n = 1 To mNameCount
        why = ""
        u = UCase$(mNm(n).refersTo)
        If InStr(u, "#REF!") > 0 Then
            why = "refers to deleted cells (#REF!)"
        ElseIf mNm(n).sheet > 0 Then
            With mNm(n)
                If .r1 = .r2 And .c1 = .c2 And InArea(.sheet, .r1, .c1) Then
                    i = .r1 - mS(.sheet).r0 + 1: j = .c1 - mS(.sheet).c0 + 1
                    If VarType(mS(.sheet).v(i, j)) = VALUE_ERROR Then why = "its cell shows " & modProblems.ErrorText(mS(.sheet).v(i, j))
                End If
            End With
        ElseIf u = "=NA()" Then
            why = "always returns #N/A"
        ElseIf InStr(u, "LAMBDA(") = 0 And InStr(u, "LET(") = 0 And Not (u Like "*""*[#]*""*") Then
            If u Like "*[#]N/A*" Or u Like "*[#]VALUE!*" Or u Like "*[#]NUM!*" Or u Like "*[#]DIV/0!*" _
               Or u Like "*[#]NAME[?]*" Or u Like "*[#]NULL!*" Then why = "contains an error value"
        End If
        If Len(why) > 0 Then AddHit C_NAMEERR, mNm(n).scope, 1, 0, 0, 0, 0, why & "   " & Left$(mNm(n).refersTo, 900), mNm(n).label
    Next n
End Sub

Private Sub CheckWorkbook(ByVal wb As Workbook)
    Dim x As Variant, i As Long, cn As Object
    On Error Resume Next
    x = Empty
    x = wb.LinkSources(xlExcelLinks)
    If IsArray(x) Then
        For i = LBound(x) To UBound(x)
            AddHit C_LINKS, 0, 1, 0, 0, 0, 0, CStr(x(i)), Mid$(x(i), InStrRev(Replace(x(i), "/", "\"), "\") + 1)
        Next i
    End If
    x = Empty
    x = wb.LinkSources(xlOLELinks)                          ' DDE and OLE links together
    If IsArray(x) Then mCount(C_DDE, 0) = UBound(x) - LBound(x) + 1
    For Each cn In wb.Connections                           ' the name only: a connection string can hold a password
        AddHit C_CONNECTIONS, 0, 1, 0, 0, 0, 0, ConnectionKind(cn.Type) & IIf(Len(cn.description) > 0, "   " & cn.description, ""), cn.name
    Next cn
    On Error GoTo 0
End Sub

Private Function ConnectionKind(ByVal t As Long) As String
    Select Case t
        Case 1: ConnectionKind = "OLE DB (includes Power Query)"
        Case 2: ConnectionKind = "ODBC"
        Case 3: ConnectionKind = "XML map"
        Case 4: ConnectionKind = "Text file"
        Case 5: ConnectionKind = "Web query"
        Case 6: ConnectionKind = "Data feed"
        Case 7: ConnectionKind = "Data model"
        Case 8: ConnectionKind = "Worksheet"
        Case Else: ConnectionKind = "Other"
    End Select
End Function

' ----------------------------------------------------------------------------
'  The items: group, title, export tab, what it means
' ----------------------------------------------------------------------------
Private Sub SetupItems()
    mOrderCount = 0
    Item "Workbook", C_WARNINGS, "Warnings", "Warnings", "What deserves a look first, including anything that could not be scanned."
    Item "Workbook", C_LINKS, "Linked workbooks", "Links", "Other workbooks this one reads. Always for the whole workbook."
    Item "Workbook", C_CONNECTIONS, "Data connections", "Connections", "Every connection and query, refreshed or not. Always for the whole workbook."
    Item "Workbook", C_DDE, "DDE and OLE links", "DDE", "Links to other programs (count only)."
    Item "Workbook", C_VISIBLE, "Visible sheets", "Visible sheets", ""
    Item "Workbook", C_HIDDEN, "Hidden sheets", "Hidden sheets", "Right-click a sheet tab > Unhide shows these."
    Item "Workbook", C_VERYHIDDEN, "Very hidden sheets", "Very hidden sheets", "Not in the Unhide list; only the VBA editor shows them."

    Item "Formulas", C_FORMULAS, "All formulas", "Formulas", "Cells holding a formula. Cells filled by a spilled formula are listed under Cells."
    Item "Formulas", C_DISTINCT, "Distinct formulas", "Distinct formulas", "Each different formula once per sheet. A formula filled down is one formula."
    Item "Formulas", C_ONEOFF, "One-off formulas", "One-off formulas", "Formulas found in a single cell of the sheet."
    Item "Formulas", C_COPIED, "Copied formulas", "Copied formulas", "The same formula, compared as copied, in more than one cell of the sheet."
    Item "Formulas", C_INCONSISTENT, "Inconsistent", "Inconsistent", "Differs from matching formulas on both sides of it."
    Item "Formulas", C_TYPEDOVER, "Typed over", "Typed over", "A typed number where the cells on both sides hold the same formula."
    Item "Formulas", C_ERRORS, "With errors", "Errors", "Every formula showing an error, started here or passed on."
    Item "Formulas", C_ERR_START, "Errors that start here", "Errors - start", "Fix these first: the others only pass them on."
    Item "Formulas", C_NUMCONST, "With typed numbers", "Typed numbers", "Any number inside a formula."
    Item "Formulas", C_NUMCONST_X, "With unusual typed numbers", "Unusual numbers", "The same without the everyday 0, 1, 2, 12 and 100."
    Item "Formulas", C_TXTCONST, "With typed text", "Typed text", "Text in quotes inside a formula."
    Item "Formulas", C_NESTEDIF, "With nested IFs", "Nested IFs", "An IF inside an IF, and how many levels."
    Item "Formulas", C_NOREF, "Without cell references", "No references", "Uses no cell, name or table."
    Item "Formulas", C_REFBLANK, "Using blank cells", "Uses blanks", "At least one cell it refers to is blank. Whole columns (A:A) do not count."
    Item "Formulas", C_REFHIDDEN, "Using hidden cells", "Uses hidden", "Refers to a hidden row, column or other sheet."
    Item "Formulas", C_REFTEXT, "Using text cells", "Uses text", "At least one cell it refers to holds text."
    Item "Formulas", C_REFEXT, "Using other workbooks", "Uses workbooks", ""
    Item "Formulas", C_ASTEXT, "Formatted as text", "Formatted as text", "Formulas in Text-formatted cells, and text that only looks like a formula."
    Item "Formulas", C_ARR_SPILL, "Spilling formulas", "Spilling formulas", "Dynamic array formulas that fill other cells."
    Item "Formulas", C_ARR_ONE, "Array formulas, one result", "Arrays - one cell", "Work on arrays but return one cell."
    Item "Formulas", C_ARR_OLD, "Old-style {array} formulas", "Arrays - old style", "Entered with Ctrl+Shift+Enter, and What-If data tables."
    Item "Formulas", C_NUMERIC, "Returning numbers", "Returns numbers", ""
    Item "Formulas", C_DATE, "Returning dates or times", "Returns dates", "Decided by the cell's number format, as Excel does."
    Item "Formulas", C_TEXT, "Returning text", "Returns text", "Includes formulas that return empty text."
    Item "Formulas", C_LOGICAL, "Returning TRUE or FALSE", "Returns TRUE-FALSE", ""
    Item "Formulas", C_PLUS, "Starting with +", "Starts with +", "The + does nothing. It is often a habit from Lotus 1-2-3."
    Item "Formulas", C_MINUS, "Starting with -", "Starts with -", "The sign is flipped at the start of the formula."

    Item "Cells", C_OCCUPIED, "Occupied cells", "Occupied", "Every cell that is not blank (count only)."
    Item "Cells", C_TYPEDNUM, "Typed numbers and dates", "Numbers", ""
    Item "Cells", C_TYPEDTEXT, "Typed text", "Text", "Includes labels and headings."
    Item "Cells", C_TYPEDOTHER, "Typed TRUE, FALSE or errors", "Other typed", ""
    Item "Cells", C_SPILLED, "Filled by array formulas", "Filled by arrays", "Results, not inputs: the formula is in another cell. One line per block."
    Item "Cells", C_USED, "Used inputs", "Used inputs", "Typed cells that a formula on ANY sheet uses, directly, in a range or through a name."
    Item "Cells", C_UNUSED, "Unused inputs", "Unused inputs", "Typed cells no formula uses. Labels are normal here; numbers deserve a look. Charts are not checked."
    Item "Cells", C_DEPENDENTS, "Cells with dependents", "With dependents", "Any cell that a formula on any sheet uses."
    Item "Cells", C_TEXTNUM, "Numbers stored as text", "Numbers as text", "Sums skip these."
    Item "Cells", C_INVISIBLE, "Invisible cells", "Invisible", "Text the color of its background, or the number format ;;;."
    Item "Cells", C_UNLOCKED, "Unlocked cells", "Unlocked", "Can be edited when the sheet is protected."
    Item "Cells", C_MERGED, "Merged areas", "Merged", ""
    Item "Cells", C_COMMENTS, "Comments and notes", "Comments", ""
    Item "Cells", C_VALIDATION, "With data validation", "Validation", "Counts cells, lists areas."
    Item "Cells", C_CONDFORMAT, "With conditional formatting", "Conditional formats", "Counts cells, lists areas."
    Item "Cells", C_BLANKREF, "Blank cells a formula uses", "Used blanks", "Within the used range of each sheet."
    Item "Cells", C_BLANK, "Blank cells", "Blank", "Within the used range of each sheet (count only)."

    Item "Rows, columns and names", C_HIDDENRC, "Hidden rows and columns", "Hidden rows-cols", "Within the used range of each sheet."
    Item "Rows, columns and names", C_NAMES, "Named items", "Names", "Workbook names are always listed; a sheet's own names follow the filter."
    Item "Rows, columns and names", C_NAMEERR, "Named items with errors", "Name errors", "A LAMBDA that returns an error on purpose is not listed."
End Sub

Private Sub Item(ByVal grp As String, ByVal id As Long, ByVal title As String, ByVal tabName As String, ByVal help As String)
    mOrderCount = mOrderCount + 1
    mOrder(mOrderCount) = id
    mGroup(id) = grp: mTitle(id) = title: mTab(id) = tabName: mHelp(id) = help
End Sub
