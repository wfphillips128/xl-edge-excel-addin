Attribute VB_Name = "modCopyStyles"
Option Explicit
Option Private Module

' ============================================================================
'  modCopyStyles
'  Copy Styles Between Workbooks. The source workbook is only read.
'
'  HOW A STYLE IS COPIED. Everything a style holds is read into a list of texts (a
'  "snapshot"), written to the other workbook, read back and compared. So "copied"
'  means it was checked. If a style cannot be copied exactly, a new one is removed
'  again and a replaced one is put back to how it was, and it is reported as failed.
'
'  THE DESTINATION MUST BE THE ACTIVE WORKBOOK. Excel writes a style's number format and fill
'  to the workbook the style belongs to, but its font and borders to whichever workbook is
'  active, even adding the style there. So the destination is made active first, that is
'  checked before every write, and the workbook you were in is made active again afterwards.
'
'  Theme colors and theme fonts stay linked to the theme: "Accent 1" becomes the
'  destination's Accent 1, which may be another color than in the source.
' ============================================================================

Public Const STYLES_TITLE As String = "Copy Styles Between Workbooks"
Public Const SM_KEEP As Long = 1                       ' a style with that name is there: leave it alone
Public Const SM_REPLACE As Long = 2
Public Const SM_ADD As Long = 3                        ' copy it under a new name

' Places in a snapshot. The six Include switches come first and are written last, because
' setting, say, a fill switches "includes a fill" on.
Private Const S_INC As Long = 0                        ' 0 to 5: number, font, alignment, border, fill, protection
Private Const S_NUMFMT As Long = 6
Private Const S_FONT As Long = 7                       ' 7 to 13
Private Const S_ALIGN As Long = 14                     ' 14 to 20
Private Const S_BORDER As Long = 21                    ' 21 to 26
Private Const S_FILL As Long = 27
Private Const S_PROTECT As Long = 28                   ' 28, 29
Private Const S_LAST As Long = 29

Public Sub UI_CopyStyles()
    Dim f As frmCopyStyles
    If ActiveWorkbook Is Nothing Then
        MsgBox "Please open a workbook first.", vbInformation, STYLES_TITLE
        Exit Sub
    End If
    If WorkbooksWithWindow().count < 2 Then
        MsgBox "Open both workbooks first: the one to copy styles from and the one to copy them to.", vbInformation, STYLES_TITLE
        Exit Sub
    End If
    Set f = New frmCopyStyles
    modModernUI.CenterOnExcel f
    f.Show vbModal
    Unload f
End Sub

' The names of the open workbooks that have a visible window. A hidden one, such as the
' Personal Macro Workbook, cannot be made active.
Public Function WorkbooksWithWindow() As Collection
    Dim wb As Workbook, w As Window
    Set WorkbooksWithWindow = New Collection
    For Each wb In Application.Workbooks
        For Each w In wb.Windows
            If w.Visible Then WorkbooksWithWindow.Add wb.name: Exit For
        Next w
    Next wb
End Function

' The names of a workbook's styles, in lower case, for "is it there already?".
Public Function StyleNames(ByVal wb As Workbook) As Object
    Dim d As Object, st As Style
    Set d = CreateObject("Scripting.Dictionary")
    For Each st In wb.Styles
        d(LCase$(st.name)) = st.name
    Next st
    Set StyleNames = d
End Function

' names: an array of style names in src. Returns a sentence with the counts; details lists every
' style that was not simply copied, one per line.
Public Function CopyStylesTo(ByVal src As Workbook, ByVal dst As Workbook, ByVal names As Variant, ByVal mode As Long, _
                             ByRef details As String) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim there As Object, nm As Variant, target As String, why As String, from As Variant
    Dim added As Long, replaced As Long, same As Long, kept As Long, failed As Long, exists As Boolean
    Dim screenWas As Boolean, was As Workbook, n As Long, msg As String
    details = ""
    msg = ProtectedSheetIn(dst)
    If Len(msg) > 0 Then
        CopyStylesTo = "Nothing was copied. The sheet '" & msg & "' in " & dst.name & " is protected, and Excel does not allow " & _
                       "style changes while any sheet is protected. Unprotect it and try again."
        Exit Function
    End If
    screenWas = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set was = ActiveWorkbook
    On Error GoTo Failed
    dst.Activate
    Set there = StyleNames(dst)
    For Each nm In names
        target = nm
        why = ""
        exists = there.Exists(LCase$(nm))
        If exists Then target = there(LCase$(nm))
        If Not ReadNamed(src, CStr(nm), from, why) Then
            failed = failed + 1
        ElseIf SameAlready(dst, target, exists, from) Then
            same = same + 1
        ElseIf exists And mode = SM_KEEP Then
            kept = kept + 1
            details = details & nm & ": kept as it is in " & dst.name & vbCrLf
        Else
            If exists And mode = SM_ADD Then target = FreeName(there, CStr(nm)): exists = False
            why = PutStyle(dst, target, exists, from)
            If Len(why) > 0 Then
                failed = failed + 1
            ElseIf exists Then
                replaced = replaced + 1
            Else
                added = added + 1
                there(LCase$(target)) = target
                If target <> nm Then details = details & nm & ": added as '" & target & "'" & vbCrLf
            End If
        End If
        If Len(why) > 0 Then details = details & nm & ": FAILED, " & why & vbCrLf
    Next nm
    GoSub PutBack
    CopyStylesTo = "Added " & added & ", replaced " & replaced & ", already the same " & same & ", kept " & kept & ", failed " & failed & "."
    Exit Function
Failed:
    n = Err.Number
    msg = Err.description
    GoSub PutBack
    Err.Raise n, , msg
PutBack:
    On Error Resume Next
    If Not was Is Nothing Then was.Activate
    Application.ScreenUpdating = screenWas
    On Error GoTo 0
    Return
End Function

Private Function ProtectedSheetIn(ByVal wb As Workbook) As String
    Dim sh As Object
    For Each sh In wb.Sheets
        If sh.ProtectContents Then ProtectedSheetIn = sh.name: Exit Function
    Next sh
End Function

Private Function ReadNamed(ByVal wb As Workbook, ByVal nm As String, ByRef v As Variant, ByRef why As String) As Boolean
    Dim st As Style
    On Error Resume Next
    Set st = wb.Styles(nm)
    On Error GoTo 0
    If st Is Nothing Then why = "it is no longer in " & wb.name Else ReadNamed = ReadStyle(st, v, why)
End Function

Private Function FreeName(ByVal there As Object, ByVal nm As String) As String
    Dim n As Long
    n = 2
    Do
        FreeName = Left$(nm, 245) & " (" & n & ")"
        n = n + 1
    Loop While there.Exists(LCase$(FreeName))
End Function

' "" when the style now holds exactly what was asked; otherwise why not, with everything as it was before.
Private Function PutStyle(ByVal dst As Workbook, ByVal nm As String, ByVal exists As Boolean, ByVal v As Variant) As String
    Dim st As Style, before As Variant, why As String
    If Not ActiveWorkbook Is dst Then PutStyle = dst.name & " could not be made the active workbook": Exit Function
    If exists Then
        Set st = dst.Styles(nm)
        If Not ReadStyle(st, before, why) Then PutStyle = "the one it would replace has " & why: Exit Function
    Else
        On Error Resume Next
        Set st = dst.Styles.Add(nm)
        why = Err.description
        On Error GoTo 0
        If st Is Nothing Then PutStyle = "Excel would not add it (" & why & ")": Exit Function
    End If
    PutStyle = WriteStyle(st, v)
    If Len(PutStyle) = 0 Then If Not SameStyle(st, v) Then PutStyle = "the copy did not come out the same"
    If Len(PutStyle) > 0 Then
        On Error Resume Next
        If exists Then
            WriteStyle st, before
        Else
            st.Delete
            If Err.Number <> 0 Then PutStyle = PutStyle & "; an unfinished style with that name was left behind"
        End If
    End If
End Function

' On its own because VBA works out both sides of an And, and dst.Styles fails for a name that is not there.
Private Function SameAlready(ByVal dst As Workbook, ByVal nm As String, ByVal exists As Boolean, ByVal v As Variant) As Boolean
    If exists Then SameAlready = SameStyle(dst.Styles(nm), v)
End Function

Private Function SameStyle(ByVal st As Style, ByVal v As Variant) As Boolean
    Dim x As Variant, why As String
    If ReadStyle(st, x, why) Then SameStyle = (Join(x, vbLf) = Join(v, vbLf))
End Function

' ----------------------------------------------------------------------------
'  Snapshots. Only the parts a style includes are kept; the rest stays "".
' ----------------------------------------------------------------------------
Private Function ReadStyle(ByVal st As Style, ByRef v As Variant, ByRef why As String) As Boolean
    Dim s() As String, i As Long
    ReDim s(0 To S_LAST)
    On Error GoTo Failed
    s(0) = YN(st.IncludeNumber): s(1) = YN(st.IncludeFont): s(2) = YN(st.IncludeAlignment)
    s(3) = YN(st.IncludeBorder): s(4) = YN(st.IncludePatterns): s(5) = YN(st.IncludeProtection)
    If st.IncludeNumber Then s(S_NUMFMT) = st.NumberFormat
    If st.IncludeFont Then
        With st.Font
            s(S_FONT) = .ThemeFont & "|" & .name
            s(S_FONT + 1) = Plain(.Size)
            s(S_FONT + 2) = YN(.bold) & YN(.Italic)
            s(S_FONT + 3) = CStr(.Underline)
            s(S_FONT + 4) = YN(.Strikethrough)
            s(S_FONT + 5) = YN(.Superscript) & YN(.Subscript)
        End With
        s(S_FONT + 6) = modUndo.ColorAsText(st.Font, True)
    End If
    If st.IncludeAlignment Then
        s(S_ALIGN) = CStr(st.HorizontalAlignment)
        s(S_ALIGN + 1) = CStr(st.VerticalAlignment)
        s(S_ALIGN + 2) = YN(st.WrapText)
        s(S_ALIGN + 3) = CStr(st.Orientation)
        s(S_ALIGN + 4) = CStr(IndentOf(st))
        s(S_ALIGN + 5) = YN(st.ShrinkToFit)
        s(S_ALIGN + 6) = CStr(st.ReadingOrder)
    End If
    If st.IncludeBorder Then
        For i = 0 To 5
            With st.Borders(SideOf(i))
                If .LineStyle = xlLineStyleNone Then
                    s(S_BORDER + i) = "N"
                Else
                    s(S_BORDER + i) = .LineStyle & "/" & .weight & "/" & modUndo.ColorAsText(st.Borders(SideOf(i)), True)
                End If
            End With
        Next i
    End If
    If st.IncludePatterns Then
        With st.Interior
            If .Pattern = xlPatternNone Then
                s(S_FILL) = "N"
            ElseIf .Pattern = xlPatternLinearGradient Or .Pattern = xlPatternRectangularGradient Then
                why = "a gradient fill, which cannot be copied this way"
                Exit Function
            Else
                s(S_FILL) = .Pattern & "/" & modUndo.ColorAsText(st.Interior, True) & "/" & IIf(.Pattern = xlPatternSolid, "", .PatternColor)
            End If
        End With
    End If
    If st.IncludeProtection Then
        s(S_PROTECT) = YN(st.Locked)
        s(S_PROTECT + 1) = YN(st.FormulaHidden)
    End If
    v = s
    ReadStyle = True
    Exit Function
Failed:
    why = "it could not be read (" & Err.description & ")"
End Function

Private Function WriteStyle(ByVal st As Style, ByVal v As Variant) As String
    Dim i As Long, a As Variant
    On Error GoTo Failed
    If v(0) = "Y" Then st.NumberFormat = v(S_NUMFMT)
    If v(1) = "Y" Then
        With st.Font
            a = Split(v(S_FONT), "|")
            If Val(a(0)) = xlThemeFontNone Then .name = a(1) Else .ThemeFont = Val(a(0))
            .Size = Val(v(S_FONT + 1))
            .bold = (Left$(v(S_FONT + 2), 1) = "Y")
            .Italic = (Right$(v(S_FONT + 2), 1) = "Y")
            .Underline = Val(v(S_FONT + 3))
            .Strikethrough = (v(S_FONT + 4) = "Y")
            .Superscript = (Left$(v(S_FONT + 5), 1) = "Y")
            If Left$(v(S_FONT + 5), 1) <> "Y" Then .Subscript = (Right$(v(S_FONT + 5), 1) = "Y")
        End With
        modUndo.SetColorFromText st.Font, v(S_FONT + 6)
    End If
    If v(2) = "Y" Then
        st.HorizontalAlignment = Val(v(S_ALIGN))
        st.VerticalAlignment = Val(v(S_ALIGN + 1))
        st.WrapText = (v(S_ALIGN + 2) = "Y")
        st.Orientation = Val(v(S_ALIGN + 3))
        If IndentOf(st) <> Val(v(S_ALIGN + 4)) Then st.IndentLevel = Val(v(S_ALIGN + 4))
        st.ShrinkToFit = (v(S_ALIGN + 5) = "Y")
        st.ReadingOrder = Val(v(S_ALIGN + 6))
    End If
    If v(3) = "Y" Then
        For i = 0 To 5
            If v(S_BORDER + i) = "N" Then st.Borders(SideOf(i)).LineStyle = xlLineStyleNone
        Next i
        For i = 0 To 5
            If v(S_BORDER + i) <> "N" Then
                a = Split(v(S_BORDER + i), "/")
                st.Borders(SideOf(i)).LineStyle = Val(a(0))
                st.Borders(SideOf(i)).weight = Val(a(1))
                modUndo.SetColorFromText st.Borders(SideOf(i)), CStr(a(2))
            End If
        Next i
    End If
    If v(4) = "Y" Then
        If v(S_FILL) = "N" Then
            st.Interior.Pattern = xlPatternNone
        Else
            a = Split(v(S_FILL), "/")
            st.Interior.Pattern = Val(a(0))
            If Len(a(2)) > 0 Then st.Interior.PatternColor = Val(a(2))
            modUndo.SetColorFromText st.Interior, CStr(a(1))
        End If
    End If
    If v(5) = "Y" Then
        st.Locked = (v(S_PROTECT) = "Y")
        st.FormulaHidden = (v(S_PROTECT + 1) = "Y")
    End If
    st.IncludeNumber = (v(0) = "Y"): st.IncludeFont = (v(1) = "Y"): st.IncludeAlignment = (v(2) = "Y")
    st.IncludeBorder = (v(3) = "Y"): st.IncludePatterns = (v(4) = "Y"): st.IncludeProtection = (v(5) = "Y")
    Exit Function
Failed:
    WriteStyle = "Excel refused part of it (" & Err.description & ")"
End Function

' A style without an indent answers Null. "As Object" matters: through "As Style" Excel promises a
' number, so VBA stops with "Invalid use of Null" before the answer can be looked at.
Private Function IndentOf(ByVal st As Object) As Long
    Dim x As Variant
    x = st.IndentLevel
    If Not IsNull(x) Then IndentOf = x
End Function

Private Function SideOf(ByVal i As Long) As Long
    SideOf = Choose(i + 1, xlLeft, xlRight, xlTop, xlBottom, xlDiagonalDown, xlDiagonalUp)
End Function

Private Function YN(ByVal b As Variant) As String
    YN = IIf(CBool(b), "Y", "N")
End Function

Private Function Plain(ByVal x As Double) As String
    Plain = Trim$(Str$(x))                             ' "." for decimals in every country
End Function
