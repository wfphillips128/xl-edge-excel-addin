VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsUndoBlock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' =============================================================================
' clsUndoBlock - remembers one rectangle of cells for modUndo: what was in the
' cells, and the formats a command is about to change.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' HOW FORMATS ARE SAVED. Asking Excel for, say, the number format of a whole range
' gives one answer when every cell agrees and Null when they differ. So: ask for the
' whole block; on Null, cut it in half and ask again. A million cells that share a
' format take one question, not a million. Each answer is a "piece": a rectangle, a
' property and its value, written as text so that two snapshots can be compared.
'
' WHY NOT COPY THE CELLS SOMEWHERE AND PASTE THEM BACK. Pasting formats breaks a
' conditional formatting rule into fragments, and pasting formulas from another
' workbook turns them into links.
'
' It never guesses: anything it cannot put back exactly (a data table, a gradient
' fill, too many cells) makes Capture return False, with the reason in Problem.
' =============================================================================
Option Explicit

' ---- properties a piece can hold
Private Const P_STYLE As Long = 1
Private Const P_NUMFMT As Long = 2
Private Const P_FNAME As Long = 3
Private Const P_FSIZE As Long = 4
Private Const P_FBOLD As Long = 5
Private Const P_FITALIC As Long = 6
Private Const P_FUNDER As Long = 7
Private Const P_FSTRIKE As Long = 8
Private Const P_FCOLOR As Long = 9
Private Const P_FILL As Long = 10
Private Const P_HALIGN As Long = 11
Private Const P_VALIGN As Long = 12
Private Const P_INDENT As Long = 13
Private Const P_WRAP As Long = 14
Private Const P_ORIENT As Long = 15
Private Const P_LOCKED As Long = 16
Private Const P_BLEFT As Long = 17                   ' 17 to 22: the six borders
Private Const P_BRIGHT As Long = 18
Private Const P_BTOP As Long = 19
Private Const P_BBOTTOM As Long = 20
Private Const P_BDOWN As Long = 21
Private Const P_BUP As Long = 22
Private Const P_MERGE As Long = 23
Private Const P_ROWHT As Long = 24
Private Const P_COLWD As Long = 25
Private Const P_RICH As Long = 26
Private Const P_RULES As Long = 27
Private Const P_QUOTE As Long = 28

' ---- how a cell's content is stored: a constant as itself, the rest as tagged text
Private Const T_FORMULA As String = "F"
Private Const T_SPILL As String = "S"                ' filled by a dynamic array in another cell
Private Const T_ARRAY As String = "A"                ' part of an old {array} formula

Private Const MAX_SECONDS As Double = 4              ' longer than this and the command is not undoable

Private mSheet As Worksheet
Private mR1 As Long, mC1 As Long, mR2 As Long, mC2 As Long
Private mWhat As Long
Private mCells As Variant                            ' 2-D, or Empty when content is not saved
Private mArrays As Collection                        ' address | formula of each old array
Private mN As Long
Private mP() As Long, mA() As Long, mB() As Long, mC() As Long, mD() As Long
Private mV() As String
Private mProblem As String
Private mStart As Double
Private mReads As Long

Public Property Get Problem() As String
    Problem = mProblem
End Property

Public Property Get HomeSheet() As Worksheet
    Set HomeSheet = mSheet
End Property

Public Property Get What() As Long
    What = mWhat
End Property

Public Function Spot() As Range
    Set Spot = Block(mR1, mC1, mR2, mC2)
End Function

Public Property Get Place() As String
    Place = mSheet.Parent.name & "|" & mSheet.CodeName & "|" & mSheet.name & "|" & mR1 & "," & mC1 & "," & mR2 & "," & mC2 & "|" & mWhat
End Property

' ----------------------------------------------------------------------------
'  Saving
' ----------------------------------------------------------------------------
Public Function Capture(ByVal rg As Range, ByVal what As Long) As Boolean
    Dim p As Long, r1 As Long, c1 As Long, r2 As Long, c2 As Long
    On Error GoTo Failed
    Set mSheet = rg.Worksheet
    mR1 = rg.Row: mC1 = rg.Column
    mR2 = mR1 + rg.rows.count - 1: mC2 = mC1 + rg.Columns.count - 1
    mWhat = what
    mN = 0
    ReDim mP(1 To 64): ReDim mA(1 To 64): ReDim mB(1 To 64): ReDim mC(1 To 64): ReDim mD(1 To 64): ReDim mV(1 To 64)
    mProblem = ""
    mStart = Timer

    If what And modUndo.UW_CONTENT Then
        If CDbl(mR2 - mR1 + 1) * CDbl(mC2 - mC1 + 1) > modUndo.UNDO_MAX_CELLS Then
            mProblem = "more than " & Format$(modUndo.UNDO_MAX_CELLS, "#,##0") & " cells"
            Exit Function
        End If
        CaptureContent
        If Len(mProblem) > 0 Then Exit Function
        Divide P_QUOTE, mR1, mC1, mR2, mC2
        Divide P_RICH, mR1, mC1, mR2, mC2
    End If
    If what And modUndo.UW_EVERYTHING Then Divide P_STYLE, mR1, mC1, mR2, mC2
    If what And (modUndo.UW_NUMFMT Or modUndo.UW_CONTENT Or modUndo.UW_EVERYTHING) Then Divide P_NUMFMT, mR1, mC1, mR2, mC2
    If what And (modUndo.UW_FONT Or modUndo.UW_EVERYTHING) Then
        Divide P_FNAME, mR1, mC1, mR2, mC2
        Divide P_FSIZE, mR1, mC1, mR2, mC2
        Divide P_FBOLD, mR1, mC1, mR2, mC2
        Divide P_FCOLOR, mR1, mC1, mR2, mC2
        If (what And modUndo.UW_CONTENT) = 0 Then Divide P_RICH, mR1, mC1, mR2, mC2
    End If
    If what And (modUndo.UW_FILL Or modUndo.UW_EVERYTHING) Then Divide P_FILL, mR1, mC1, mR2, mC2
    If what And (modUndo.UW_ALIGN Or modUndo.UW_EVERYTHING) Then
        Divide P_HALIGN, mR1, mC1, mR2, mC2
        Divide P_INDENT, mR1, mC1, mR2, mC2
    End If
    If what And modUndo.UW_EVERYTHING Then
        For p = P_FITALIC To P_FSTRIKE
            Divide p, mR1, mC1, mR2, mC2
        Next p
        Divide P_VALIGN, mR1, mC1, mR2, mC2
        Divide P_WRAP, mR1, mC1, mR2, mC2
        Divide P_ORIENT, mR1, mC1, mR2, mC2
        Divide P_LOCKED, mR1, mC1, mR2, mC2
        Divide P_RULES, mR1, mC1, mR2, mC2
    End If
    If what And (modUndo.UW_BORDER Or modUndo.UW_EVERYTHING) Then
        ' A border belongs to both cells it runs between, so include the neighbors.
        r1 = IIf(mR1 > 1, mR1 - 1, 1): c1 = IIf(mC1 > 1, mC1 - 1, 1)
        r2 = IIf(mR2 < mSheet.rows.count, mR2 + 1, mR2): c2 = IIf(mC2 < mSheet.Columns.count, mC2 + 1, mC2)
        For p = P_BLEFT To P_BUP
            Divide p, r1, c1, r2, c2
        Next p
    End If
    If what And modUndo.UW_MERGE Then Divide P_MERGE, mR1, mC1, mR2, mC2
    If what And modUndo.UW_ROWS Then Divide P_ROWHT, mR1, 1, mR2, 1
    ' Excel widens a column by itself when a new number or format does not fit, so these bring the widths along.
    If what And (modUndo.UW_COLS Or modUndo.UW_CONTENT Or modUndo.UW_NUMFMT Or modUndo.UW_EVERYTHING) Then Divide P_COLWD, 1, mC1, 1, mC2
    Capture = (Len(mProblem) = 0)
    Exit Function
Failed:
    If Len(mProblem) = 0 Then mProblem = "Excel could not read the cells (" & Err.description & ")"
End Function

Private Function Block(ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long) As Range
    Set Block = mSheet.Range(mSheet.Cells(r1, c1), mSheet.Cells(r2, c2))
End Function

Private Sub Divide(ByVal p As Long, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long)
    Dim v As String, m As Long
    If Len(mProblem) > 0 Then Exit Sub
    mReads = mReads + 1
    If mReads Mod 200 = 0 Then
        If Abs(Timer - mStart) > MAX_SECONDS Then
            mProblem = "too many different formats to remember"
            Exit Sub
        End If
    End If
    If ReadValue(Block(r1, c1, r2, c2), p, (r1 = r2 And c1 = c2), v) Then
        If Len(v) > 0 Then AddPiece p, r1, c1, r2, c2, v
    ElseIf Len(mProblem) > 0 Then
        Exit Sub
    ElseIf r1 = r2 And c1 = c2 Then
        mProblem = "a format Excel does not describe in " & mSheet.name & "!" & mSheet.Cells(r1, c1).Address(False, False)
    ElseIf r2 - r1 >= c2 - c1 Then
        m = (r1 + r2) \ 2
        Divide p, r1, c1, m, c2
        Divide p, m + 1, c1, r2, c2
    Else
        m = (c1 + c2) \ 2
        Divide p, r1, c1, r2, m
        Divide p, r1, m + 1, r2, c2
    End If
End Sub

Private Sub AddPiece(ByVal p As Long, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long, ByVal v As String)
    mN = mN + 1
    If mN > UBound(mP) Then
        ReDim Preserve mP(1 To 2 * mN): ReDim Preserve mA(1 To 2 * mN): ReDim Preserve mB(1 To 2 * mN)
        ReDim Preserve mC(1 To 2 * mN): ReDim Preserve mD(1 To 2 * mN): ReDim Preserve mV(1 To 2 * mN)
    End If
    mP(mN) = p: mA(mN) = r1: mB(mN) = c1: mC(mN) = r2: mD(mN) = c2: mV(mN) = v
End Sub

' True with the value when every cell of r agrees; False when they differ. An empty value means
' "nothing to remember here" and no piece is kept.
Private Function ReadValue(ByVal r As Range, ByVal p As Long, ByVal isOne As Boolean, ByRef v As String) As Boolean
    Dim x As Variant, c As Range, done As Object
    v = ""
    Select Case p
        Case P_STYLE
            On Error Resume Next
            x = Null
            x = r.Style.name
            On Error GoTo 0
        Case P_NUMFMT: x = r.NumberFormat
        Case P_FNAME
            x = r.Font.name
            If Not IsNull(x) Then
                If IsNull(r.Font.ThemeFont) Then x = Null Else x = r.Font.ThemeFont & "|" & x
            End If
        Case P_FSIZE: x = Num(r.Font.Size)
        Case P_FBOLD: x = Num(r.Font.bold)
        Case P_FITALIC: x = Num(r.Font.Italic)
        Case P_FUNDER: x = Num(r.Font.Underline)
        Case P_FSTRIKE: x = Num(r.Font.Strikethrough)
        Case P_FCOLOR: x = ColorText(r.Font, isOne)
        Case P_FILL: x = FillText(r, isOne)
        Case P_HALIGN: x = Num(r.HorizontalAlignment)
        Case P_VALIGN: x = Num(r.VerticalAlignment)
        Case P_INDENT: x = Num(r.IndentLevel)
        Case P_WRAP: x = Num(r.WrapText)
        Case P_ORIENT: x = Num(r.Orientation)
        Case P_LOCKED: x = Num(r.Locked)
        Case P_BLEFT To P_BUP: x = BorderText(r.Borders(BorderIndex(p)), isOne)
        Case P_ROWHT: x = Num(r.EntireRow.rowHeight)
        Case P_COLWD: x = Num(r.EntireColumn.ColumnWidth)
        Case P_QUOTE
            x = r.PrefixCharacter
        Case P_MERGE
            x = r.MergeCells
            If Not IsNull(x) Then
                If Not CBool(x) Then
                    ReadValue = True                 ' nothing merged here
                    Exit Function
                End If
                ' All merged, but perhaps several areas side by side: keep each area once.
                Set done = CreateObject("Scripting.Dictionary")
                For Each c In r.Cells
                    If c.Address = c.MergeArea.Cells(1, 1).Address Then done(c.MergeArea.Address(False, False)) = True
                Next c
                v = Join(done.keys, ";")
                ReadValue = True
                Exit Function
            End If
        Case P_RICH
            x = RichText(r, isOne)
        Case P_RULES
            x = r.FormatConditions.count & "|" & ValidationText(r)
    End Select
    If Len(mProblem) > 0 Then Exit Function
    If IsNull(x) Then
        ' One cell with several fonts or colors inside its text: P_RICH remembers it run by run.
        ReadValue = isOne And p >= P_FNAME And p <= P_FCOLOR
        Exit Function
    End If
    v = CStr(x)
    If p = P_RICH Or p = P_QUOTE Then
        ReadValue = True                             ' "" = plain text, nothing to remember
    Else
        If Len(v) = 0 Then v = " "
        ReadValue = True
    End If
End Function

' Numbers as text that reads back the same in every country ("." for decimals).
Private Function Num(ByVal x As Variant) As Variant
    If IsNull(x) Then
        Num = Null
    Else
        Num = Trim$(Str$(CDbl(x)))
    End If
End Function

Private Function BorderIndex(ByVal p As Long) As Long
    ' xlLeft and friends address that side of EVERY cell in a range (xlEdgeLeft is only the outline).
    BorderIndex = Choose(p - P_BLEFT + 1, xlLeft, xlRight, xlTop, xlBottom, xlDiagonalDown, xlDiagonalUp)
End Function

' A font, fill or border color: automatic, a theme color with its tint, or a fixed color.
Private Function ColorText(ByVal o As Object, ByVal isOne As Boolean) As Variant
    Dim ci As Variant, th As Variant, col As Variant
    ColorText = Null
    ci = o.ColorIndex
    col = o.color
    If IsNull(ci) Or IsNull(col) Then Exit Function
    If ci = xlColorIndexAutomatic Then ColorText = "A": Exit Function
    th = 0
    On Error Resume Next                             ' no theme color is an error, not a zero
    th = o.ThemeColor
    On Error GoTo 0
    If IsNull(th) Then Exit Function
    If th > 0 Then
        If IsNull(o.TintAndShade) Then Exit Function
        ColorText = "T" & th & ";" & Trim$(Str$(Round(o.TintAndShade, 4)))
    Else
        ' Some objects answer 0 (black) instead of Null when the colors differ.
        If col = 0 And Not isOne Then Exit Function
        ColorText = "C" & CStr(CLng(col))
    End If
End Function

Private Sub SetColor(ByVal o As Object, ByVal v As String)
    Dim parts As Variant
    Select Case Left$(v, 1)
        Case "A": o.ColorIndex = xlColorIndexAutomatic
        Case "T"
            parts = VBA.Split(Mid$(v, 2), ";")
            o.ThemeColor = CLng(parts(0))
            o.TintAndShade = Val(parts(1))
        Case "C": o.color = CLng(Mid$(v, 2))
    End Select
End Sub

Private Function FillText(ByVal r As Range, ByVal isOne As Boolean) As Variant
    Dim pat As Variant, main As Variant
    FillText = Null
    pat = r.Interior.Pattern
    If IsNull(pat) Then Exit Function
    If pat = xlPatternNone Then FillText = "N": Exit Function
    If pat = xlPatternLinearGradient Or pat = xlPatternRectangularGradient Then
        mProblem = "a gradient fill in " & r.Worksheet.name & "!" & r.Cells(1, 1).Address(False, False)
        Exit Function
    End If
    main = ColorText(r.Interior, isOne)
    If IsNull(main) Then Exit Function
    If pat = xlPatternSolid Then
        FillText = "S/" & main
    Else
        If Not isOne Then Exit Function            ' a patterned fill: cell by cell
        FillText = pat & "/" & main & "/" & CStr(CLng(r.Interior.PatternColor))
    End If
End Function

Private Sub SetFill(ByVal r As Range, ByVal v As String)
    Dim parts As Variant
    If v = "N" Then r.Interior.Pattern = xlPatternNone: Exit Sub
    parts = VBA.Split(v, "/")
    If parts(0) = "S" Then
        r.Interior.Pattern = xlPatternSolid
    Else
        r.Interior.Pattern = CLng(parts(0))
        r.Interior.PatternColor = CLng(parts(2))
    End If
    SetColor r.Interior, CStr(parts(1))
End Sub

Private Function BorderText(ByVal b As Border, ByVal isOne As Boolean) As Variant
    Dim col As Variant
    BorderText = Null
    If IsNull(b.LineStyle) Then Exit Function
    If b.LineStyle = xlLineStyleNone Then BorderText = "N": Exit Function
    If IsNull(b.weight) Then Exit Function
    col = ColorText(b, isOne)
    If IsNull(col) Then Exit Function
    BorderText = b.LineStyle & "/" & b.weight & "/" & col
End Function

Private Sub SetBorder(ByVal b As Border, ByVal v As String)
    Dim parts As Variant
    If v = "N" Then b.LineStyle = xlLineStyleNone: Exit Sub
    parts = VBA.Split(v, "/")
    b.LineStyle = CLng(parts(0))
    b.weight = CLng(parts(1))
    SetColor b, CStr(parts(2))
End Sub

Private Function ValidationText(ByVal r As Range) As String
    On Error Resume Next
    ValidationText = "none"
    ValidationText = CStr(r.Validation.Type)         ' an error when there is none, or a mixture
    Err.Clear                                        ' an answer, not a fault: it must not reach the caller's check
End Function

' ---- text with several formats inside one cell ("rich text")
Private Function FontMixed(ByVal f As Object) As Boolean
    FontMixed = IsNull(f.name) Or IsNull(f.Size) Or IsNull(f.bold) Or IsNull(f.Italic) Or IsNull(f.color) _
                Or IsNull(f.Underline) Or IsNull(f.Strikethrough) Or IsNull(f.Superscript) Or IsNull(f.Subscript)
End Function

Private Function FontText(ByVal f As Object) As String
    FontText = f.name & "^" & Num(f.Size) & "^" & Num(f.bold) & "^" & Num(f.Italic) & "^" & Num(f.Underline) & "^" & _
               Num(f.Strikethrough) & "^" & Num(f.Superscript) & "^" & Num(f.Subscript) & "^" & ColorText(f, True) & "^" & f.ThemeFont
End Function

Private Function RichText(ByVal r As Range, ByVal isOne As Boolean) As Variant
    Dim n As Long, i As Long, from As Long, nowIs As String, last As String, out As String
    If Not FontMixed(r.Font) Then RichText = "": Exit Function
    If Not isOne Then RichText = Null: Exit Function
    n = Len(CStr(r.Value2))
    For i = 1 To n
        nowIs = FontText(r.Characters(i, 1).Font)
        If nowIs <> last Then
            If i > 1 Then out = out & from & "^" & (i - from) & "^" & last & "~"
            from = i
            last = nowIs
        End If
    Next i
    RichText = out & from & "^" & (n + 1 - from) & "^" & last
End Function

Private Sub SetRich(ByVal c As Range, ByVal v As String)
    Dim runs As Variant, x As Variant, a As Variant
    runs = VBA.Split(v, "~")
    For Each x In runs
        a = VBA.Split(x, "^")
        With c.Characters(CLng(a(0)), CLng(a(1))).Font
            If Val(a(11)) = xlThemeFontNone Then .name = a(2) Else .ThemeFont = Val(a(11))
            .Size = Val(a(3))
            .bold = (Val(a(4)) <> 0)
            .Italic = (Val(a(5)) <> 0)
            .Underline = Val(a(6))
            .Strikethrough = (Val(a(7)) <> 0)
            If Val(a(8)) <> 0 Then
                .Superscript = True
            ElseIf Val(a(9)) <> 0 Then
                .Subscript = True
            Else
                .Superscript = False
                .Subscript = False
            End If
        End With
        SetColor c.Characters(CLng(a(0)), CLng(a(1))).Font, CStr(a(10))
    Next x
End Sub

' ---- what is in the cells
Private Sub CaptureContent()
    Dim rg As Range, vals As Variant, f As Variant, r As Long, c As Long, o As Object
    Dim hs As Variant, ha As Variant, cell As Range, arr As Range, t As String
    Set rg = Block(mR1, mC1, mR2, mC2)
    vals = modXLEdgeHelpers.CellGrid(rg.Value2)
    f = modXLEdgeHelpers.CellGrid(modXLEdgeHelpers.CellFormulas(rg))
    For r = 1 To UBound(vals, 1)
        For c = 1 To UBound(vals, 2)
            If VarType(f(r, c)) = vbString Then
                If Left$(f(r, c), 1) = "=" Then
                    ' Text that merely starts with "=" has itself as its value.
                    t = ""
                    If VarType(vals(r, c)) = vbString Then t = vals(r, c)
                    If t <> f(r, c) Then vals(r, c) = Tagged(T_FORMULA, CStr(f(r, c)))
                End If
            End If
        Next c
    Next r
    Set mArrays = New Collection
    ha = rg.HasArray
    Set o = rg
    On Error Resume Next                             ' Excel 2016 and 2019 have no spilling
    hs = False
    hs = o.HasSpill
    On Error GoTo 0
    If IsNull(ha) Then ha = True
    If IsNull(hs) Then hs = True
    If ha Or hs Then
        For r = 1 To UBound(vals, 1)
            For c = 1 To UBound(vals, 2)
                If Not IsEmpty(vals(r, c)) Then
                    Set cell = rg.Cells(r, c)
                    Set o = cell
                    If ha Then
                        If cell.HasArray Then
                            Set arr = cell.CurrentArray
                            t = CStr(arr.FormulaArray)
                            If UCase$(Left$(t, 7)) = "=TABLE(" Then mProblem = "a What-If data table": Exit Sub
                            If Len(t) > 255 Then mProblem = "a long {array} formula": Exit Sub
                            t = arr.Address(False, False) & "|" & t
                            vals(r, c) = Tagged(T_ARRAY, t)
                            On Error Resume Next     ' the key keeps each array once
                            mArrays.Add t, t
                            On Error GoTo 0
                        End If
                    End If
                    If hs Then
                        If o.HasSpill Then
                            If o.SpillParent.Address <> cell.Address Then vals(r, c) = Tagged(T_SPILL, "")
                        End If
                    End If
                End If
            Next c
        Next r
    End If
    mCells = vals
End Sub

Private Function Tagged(ByVal tag As String, ByVal s As String) As String
    Tagged = Chr$(1) & tag & s
End Function

Private Function TagOf(ByVal v As Variant) As String
    If VarType(v) <> vbString Then Exit Function
    If Left$(v, 1) = Chr$(1) Then TagOf = Mid$(v, 2, 1)
End Function

' ----------------------------------------------------------------------------
'  Comparing
' ----------------------------------------------------------------------------
Private Function SameValue(ByVal a As Variant, ByVal b As Variant) As Boolean
    If VarType(a) <> VarType(b) Then Exit Function
    If IsEmpty(a) Then
        SameValue = True
    ElseIf IsError(a) Then
        SameValue = (CStr(a) = CStr(b))
    Else
        SameValue = (a = b)
    End If
End Function

Public Function SameAs(ByVal other As clsUndoBlock) As Boolean
    Dim r As Long, c As Long
    If other Is Nothing Then Exit Function
    If other.PieceText() <> PieceText() Then Exit Function
    If (mWhat And modUndo.UW_CONTENT) <> 0 Then
        For r = 1 To UBound(mCells, 1)
            For c = 1 To UBound(mCells, 2)
                If Not SameValue(mCells(r, c), other.ContentAt(r, c)) Then Exit Function
            Next c
        Next r
    End If
    SameAs = True
End Function

Public Function ContentAt(ByVal r As Long, ByVal c As Long) As Variant
    ContentAt = mCells(r, c)
End Function

Public Function PieceText() As String
    Dim i As Long, a() As String
    If mN = 0 Then Exit Function
    ReDim a(1 To mN)
    For i = 1 To mN
        a(i) = mP(i) & ":" & mA(i) & "," & mB(i) & "," & mC(i) & "," & mD(i) & "=" & mV(i)
    Next i
    PieceText = Join(a, vbLf)
End Function

' ----------------------------------------------------------------------------
'  Putting back. nowIs is a fresh Capture of the same cells, so only differences are written.
' ----------------------------------------------------------------------------
Public Sub PutBack(ByVal nowIs As clsUndoBlock)
    Dim p As Long, pass As Long
    If mWhat And modUndo.UW_MERGE Then PutMerges
    PutPieces P_STYLE, P_STYLE
    PutPieces P_NUMFMT, P_NUMFMT
    If mWhat And modUndo.UW_CONTENT Then
        PutContent nowIs
        PutPieces P_NUMFMT, P_NUMFMT                 ' writing a date or a formula can change the format
    End If
    PutPieces P_FNAME, P_LOCKED
    For pass = 1 To 2                                ' "no border" first: clearing one can clear its neighbor's
        For p = P_BLEFT To P_BUP
            PutPieces p, p, (pass = 1)
        Next p
    Next pass
    PutPieces P_RICH, P_RICH
    PutPieces P_RULES, P_RULES
    PutPieces P_COLWD, P_COLWD
    PutPieces P_ROWHT, P_ROWHT
End Sub

Private Sub PutPieces(ByVal pFrom As Long, ByVal pTo As Long, Optional ByVal noneOnly As Boolean)
    Dim i As Long, r As Range, cur As String, one As Boolean
    For i = 1 To mN
        If mP(i) >= pFrom And mP(i) <= pTo Then
            If Not noneOnly Or mV(i) = "N" Then
                Set r = Block(mA(i), mB(i), mC(i), mD(i))
                one = (mA(i) = mC(i) And mB(i) = mD(i))
                mProblem = ""
                If Not ReadValue(r, mP(i), one, cur) Then cur = Chr$(1)
                mProblem = ""
                If cur <> mV(i) Then
                    On Error Resume Next             ' one refusal must not stop the rest; the check after finds it
                    WriteValue r, mP(i), mV(i)
                    On Error GoTo 0
                End If
            End If
        End If
    Next i
End Sub

Private Sub WriteValue(ByVal r As Range, ByVal p As Long, ByVal v As String)
    Dim a As Variant
    Select Case p
        Case P_STYLE: r.Style = v
        Case P_NUMFMT: r.NumberFormat = v
        Case P_FNAME
            a = VBA.Split(v, "|")
            If CLng(a(0)) = xlThemeFontNone Then r.Font.name = a(1) Else r.Font.ThemeFont = CLng(a(0))
        Case P_FSIZE: r.Font.Size = Val(v)
        Case P_FBOLD: r.Font.bold = (Val(v) <> 0)
        Case P_FITALIC: r.Font.Italic = (Val(v) <> 0)
        Case P_FUNDER: r.Font.Underline = Val(v)
        Case P_FSTRIKE: r.Font.Strikethrough = (Val(v) <> 0)
        Case P_FCOLOR: SetColor r.Font, v
        Case P_FILL: SetFill r, v
        Case P_HALIGN: r.HorizontalAlignment = Val(v)
        Case P_VALIGN: r.VerticalAlignment = Val(v)
        Case P_INDENT: r.IndentLevel = Val(v)
        Case P_WRAP: r.WrapText = (Val(v) <> 0)
        Case P_ORIENT: r.Orientation = Val(v)
        Case P_LOCKED: r.Locked = (Val(v) <> 0)
        Case P_BLEFT To P_BUP: SetBorder r.Borders(BorderIndex(p)), v
        Case P_RICH: SetRich r, v
        Case P_COLWD
            If Abs(Val(v) - r.Worksheet.StandardWidth) < 0.001 Then
                r.EntireColumn.UseStandardWidth = True   ' so Excel may still widen it by itself
            Else
                r.EntireColumn.ColumnWidth = Val(v)
            End If
        Case P_ROWHT
            ' A row Excel was sizing by itself should go on doing so: try that first.
            If Val(v) > 0 Then r.EntireRow.AutoFit
            If IsNull(r.EntireRow.rowHeight) Then
                r.EntireRow.rowHeight = Val(v)
            ElseIf Abs(r.EntireRow.rowHeight - Val(v)) > 0.01 Then
                r.EntireRow.rowHeight = Val(v)
            End If
        Case P_RULES
            ' Fill copies conditional formats and data validation into empty cells. Cells that had
            ' none get none back; cells that had some are left as they are.
            a = VBA.Split(v, "|")
            If a(0) = "0" Then r.FormatConditions.Delete
            If a(1) = "none" Then r.Validation.Delete
    End Select
End Sub

Private Sub PutMerges()
    Dim i As Long, x As Variant, r As Range, alerts As Boolean
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    For i = 1 To mN
        If mP(i) = P_MERGE Then
            For Each x In VBA.Split(mV(i), ";")
                Set r = mSheet.Range(x)
                If Not r.Cells(1, 1).MergeCells Then
                    ' Merging throws away everything but the first cell. If the others hold something, leave them.
                    If Application.WorksheetFunction.CountA(r) - Application.WorksheetFunction.CountA(r.Cells(1, 1)) = 0 Then r.Merge
                End If
            Next x
        End If
    Next i
    Application.DisplayAlerts = alerts
End Sub

Private Sub PutContent(ByVal nowIs As clsUndoBlock)
    Dim r As Long, c As Long, first As Long, n As Long, x As Variant, run() As Variant
    Dim nr As Long, nc As Long
    nr = UBound(mCells, 1): nc = UBound(mCells, 2)

    ' Clear first what a dynamic array or an old array will fill again.
    For c = 1 To nc
        For r = 1 To nr
            Select Case TagOf(mCells(r, c))
                Case T_SPILL, T_ARRAY
                    If Not SameValue(mCells(r, c), nowIs.ContentAt(r, c)) Then mSheet.Cells(mR1 + r - 1, mC1 + c - 1).ClearContents
            End Select
        Next r
    Next c

    ' Then write the cells that differ, a column run at a time.
    For c = 1 To nc
        first = 0
        For r = 1 To nr + 1
            If r <= nr Then
                If Differs(r, c, nowIs) Then
                    If first = 0 Then first = r
                    GoTo NextRow
                End If
            End If
            If first > 0 Then
                n = r - first
                ReDim run(1 To n, 1 To 1)
                For n = first To r - 1
                    run(n - first + 1, 1) = Writable(mCells(n, c), mSheet.Cells(mR1 + n - 1, mC1 + c - 1))
                Next n
                WriteRun Block(mR1 + first - 1, mC1 + c - 1, mR1 + r - 2, mC1 + c - 1), run
                first = 0
            End If
NextRow:
        Next r
    Next c

    For Each x In mArrays
        On Error Resume Next
        With mSheet.Range(VBA.Split(x, "|")(0))
            If IsNull(.HasArray) Then
                .FormulaArray = Mid$(x, InStr(x, "|") + 1)
            ElseIf Not .HasArray Then
                .FormulaArray = Mid$(x, InStr(x, "|") + 1)
            ElseIf .FormulaArray <> Mid$(x, InStr(x, "|") + 1) Then
                .FormulaArray = Mid$(x, InStr(x, "|") + 1)
            End If
        End With
        On Error GoTo 0
    Next x
End Sub

Private Function Differs(ByVal r As Long, ByVal c As Long, ByVal nowIs As clsUndoBlock) As Boolean
    Select Case TagOf(mCells(r, c))
        Case T_SPILL, T_ARRAY
            Exit Function                            ' comes back with its formula
    End Select
    Differs = Not SameValue(mCells(r, c), nowIs.ContentAt(r, c))
End Function

' The value to write so that the cell ends up holding exactly v.
Private Function Writable(ByVal v As Variant, ByVal cell As Range) As Variant
    If TagOf(v) = T_FORMULA Then
        ' In a cell formatted as Text a formula would arrive as text. The format is put back afterwards.
        If cell.NumberFormat = "@" Then cell.NumberFormat = "General"
        Writable = Mid$(v, 3)
    ElseIf VarType(v) = vbString Then
        If cell.NumberFormat = "@" And Len(v) > 0 Then
            Writable = v
        ElseIf Len(v) = 0 Or WasQuoted(cell) Or modXLEdgeHelpers.ReadsAsSomethingElse(CStr(v)) Then
            Writable = "'" & v
        Else
            Writable = v
        End If
    Else
        Writable = v
    End If
End Function

' True when the cell's text was typed with a leading apostrophe.
Private Function WasQuoted(ByVal cell As Range) As Boolean
    Dim i As Long
    For i = 1 To mN
        If mP(i) = P_QUOTE Then
            If cell.Row >= mA(i) And cell.Row <= mC(i) And cell.Column >= mB(i) And cell.Column <= mD(i) Then
                WasQuoted = (Trim$(mV(i)) = "'")
                Exit Function
            End If
        ElseIf mP(i) > P_QUOTE Or i > 5000 Then
            Exit Function
        End If
    Next i
End Function

Private Sub WriteRun(ByVal r As Range, ByRef run() As Variant)
    Dim i As Long
    On Error GoTo OneByOne
    modXLEdgeHelpers.WriteFormulas r, run
    Exit Sub
OneByOne:
    Resume Slow
Slow:
    On Error Resume Next                             ' a cell Excel refuses is found by the check afterwards
    For i = 1 To UBound(run, 1)
        modXLEdgeHelpers.WriteFormulas r.Cells(i, 1), run(i, 1)
    Next i
End Sub
