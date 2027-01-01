Attribute VB_Name = "modUndo"
' =============================================================================
' modUndo - Ctrl+Z for XL Edge commands.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' WHY IT IS NEEDED. As soon as a macro changes a cell, Excel empties its Undo list.
' Excel lets the macro add one entry of its own (Application.OnUndo): a caption and
' the macro to run. So each command remembers the cells first and offers that entry
' last:
'
'     If Not modUndo.Remember(TITLE_TXT, rg, UW_CONTENT) Then Exit Sub
'     ...change the cells...
'     modUndo.Offer
'
' Remember returns False only when the change is too large to take back and the user,
' told so, decides not to go on.
'
' RULES
'  - One step, for the latest command. There is no Redo.
'  - Offer does nothing when the command changed nothing.
'  - The same toggle on the same cells, several times in a row, is one step: Undo goes
'    back to how the cells looked before the first press.
'  - If the cells were changed after the command, Undo asks before overwriting them.
'  - After putting things back it compares, and says so if anything differs.
' =============================================================================
Option Explicit
Option Private Module

' What a command is about to change (add them together).
Public Const UW_CONTENT As Long = 1                 ' values and formulas (number formats come with them)
Public Const UW_NUMFMT As Long = 2
Public Const UW_FONT As Long = 4                    ' name, size, bold, color
Public Const UW_FILL As Long = 8
Public Const UW_BORDER As Long = 16
Public Const UW_ALIGN As Long = 32                  ' horizontal alignment and indent
Public Const UW_MERGE As Long = 64
Public Const UW_ROWS As Long = 128                  ' row heights
Public Const UW_COLS As Long = 256                  ' column widths
Public Const UW_EVERYTHING As Long = 512            ' every cell format, for commands that fill cells

Public Const UNDO_MAX_CELLS As Double = 300000      ' values and formulas; formats have no such limit

Private mNewTitle As String                          ' the command that is running
Private mNewBlocks As Collection
Private mNewToggle As Boolean
Private mTitle As String                             ' the command Undo would take back
Private mBefore As Collection
Private mAfter As Collection

' ----------------------------------------------------------------------------
'  For the commands
' ----------------------------------------------------------------------------
Public Function Remember(ByVal title As String, ByVal rg As Range, ByVal what As Long, _
                         Optional ByVal isToggle As Boolean) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim why As String
    StartUndo title, isToggle
    why = AddToUndo(rg, what)
    If Len(why) = 0 Then
        Remember = True
    Else
        Remember = ConfirmWithoutUndo(title, why)
    End If
End Function

' For a command that works on the selection whatever it is: a chart or a shape has no cells to
' remember, and the command goes on as it always has.
Public Function RememberSelection(ByVal title As String, ByVal what As Long, Optional ByVal isToggle As Boolean) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function
    If TypeName(Application.Selection) = "Range" Then
        RememberSelection = Remember(title, Application.Selection, what, isToggle)
    Else
        ForgetNew
        RememberSelection = True
    End If
End Function

' For commands that touch several ranges or sheets: StartUndo, then AddToUndo for each.
Public Sub StartUndo(ByVal title As String, Optional ByVal isToggle As Boolean)
    mNewTitle = title
    mNewToggle = isToggle
    Set mNewBlocks = New Collection
End Sub

' "" when remembered; otherwise the reason it cannot be, and the command is not undoable.
Public Function AddToUndo(ByVal rg As Range, ByVal what As Long) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim a As Range, b As clsUndoBlock, used As Range
    If rg Is Nothing Or mNewBlocks Is Nothing Then Exit Function
    If rg.Areas.count > 2000 Then
        AddToUndo = "the cells are in more than 2,000 separate blocks"
        ForgetNew
        Exit Function
    End If
    For Each a In rg.Areas
        ' Whole rows or columns: below and right of the used cells there is no content to remember.
        If (what And UW_CONTENT) <> 0 And a.CountLarge > UNDO_MAX_CELLS Then
            Set used = Intersect(a, a.Worksheet.UsedRange)
        Else
            Set used = a
        End If
        If Not used Is Nothing Then
            Set b = New clsUndoBlock
            If Not b.Capture(used, what) Then
                AddToUndo = b.Problem
                ForgetNew
                Exit Function
            End If
            mNewBlocks.Add b
        End If
    Next a
End Function

Public Function ConfirmWithoutUndo(ByVal title As String, ByVal why As String) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function
    ConfirmWithoutUndo = ConfirmDestructive(title & " cannot be undone this time: " & why & "." & vbCrLf & vbCrLf & _
                                            "Go ahead anyway?", title)
    If ConfirmWithoutUndo Then ForgetLast            ' Excel drops the earlier entry as soon as cells change
End Function

' The last line of a confirmation question: true whichever way AddToUndo went.
Public Function UndoHint(ByVal why As String) As String
    If Len(why) = 0 Then
        UndoHint = "You can take it back with Undo (Ctrl+Z)."
    Else
        UndoHint = "This cannot be undone: " & why & "."
    End If
End Function

Public Sub ForgetNew()
    Set mNewBlocks = Nothing
    mNewTitle = ""
    mNewToggle = False
End Sub

' The last line of a command, after FastModeOff. Also right after an error: what was changed up to
' then can still be taken back.
Public Sub Offer()
    Dim after As Collection, b As clsUndoBlock, n As clsUndoBlock, i As Long, changed As Boolean
    If mNewBlocks Is Nothing Then Exit Sub
    On Error GoTo NoUndo
    Set after = New Collection
    For Each b In mNewBlocks
        Set n = Again(b)
        If n Is Nothing Then GoTo NoUndo
        after.Add n
        If Not changed Then changed = Not b.SameAs(n)
    Next b
    If Not changed Then ForgetNew: Exit Sub

    If ContinuesToggle() Then
        Set mAfter = after                           ' keep the older "before"
    Else
        Set mBefore = mNewBlocks
        Set mAfter = after
        mTitle = mNewTitle
    End If
    ForgetNew
    Application.OnUndo "Undo " & mTitle, modXLEdgeHelpers.QualifiedMacro("modUndo.TakeBack")
    Exit Sub
NoUndo:
    ForgetNew
    ForgetLast
End Sub

Public Sub ForgetLast()
    Set mBefore = Nothing
    Set mAfter = Nothing
    mTitle = ""
End Sub

Private Function ContinuesToggle() As Boolean
    Dim i As Long
    If Not mNewToggle Or mAfter Is Nothing Or mTitle <> mNewTitle Then Exit Function
    If mAfter.count <> mNewBlocks.count Then Exit Function
    On Error GoTo No                                 ' the earlier sheet may be gone
    For i = 1 To mAfter.count
        If mAfter(i).Place <> mNewBlocks(i).Place Then Exit Function
        If Not mAfter(i).SameAs(mNewBlocks(i)) Then Exit Function
    Next i
    ContinuesToggle = True
No:
End Function

' The same cells and the same properties, as they are now. Nothing when they cannot be read.
Private Function Again(ByVal b As clsUndoBlock) As clsUndoBlock
    Dim n As clsUndoBlock
    Set n = New clsUndoBlock
    If n.Capture(b.Spot(), b.What) Then Set Again = n
End Function

' ----------------------------------------------------------------------------
'  Called by Excel when the user presses Ctrl+Z
' ----------------------------------------------------------------------------
Public Sub TakeBack()
    Dim title As String, b As clsUndoBlock, nowIs As Collection, n As clsUndoBlock, i As Long
    Dim problem As String, changed As Boolean, bad As Long, errNum As Long, errTxt As String
    If mBefore Is Nothing Then
        MsgBox "XL Edge no longer has the earlier cells, so there is nothing to put back.", vbInformation, "Undo"
        Exit Sub
    End If
    title = "Undo " & mTitle

    Set nowIs = New Collection
    For Each b In mBefore
        problem = Unreachable(b)
        If Len(problem) > 0 Then
            MsgBox "Nothing was put back: " & problem, vbExclamation, title
            Exit Sub
        End If
        i = i + 1
        Set n = Again(b)
        If n Is Nothing Then
            MsgBox "Nothing was put back: the cells could not be read.", vbExclamation, title
            Exit Sub
        End If
        nowIs.Add n
        If Not changed Then changed = Not n.SameAs(mAfter(i))
    Next b
    If changed Then
        If Not ConfirmDestructive("Some of these cells were changed after '" & mTitle & "'." & vbCrLf & vbCrLf & _
                                  "Put them back to how they were before it anyway? The later changes to them are lost.", title) Then Exit Sub
    End If

    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    For i = 1 To mBefore.count
        mBefore(i).PutBack nowIs(i)
    Next i
    Err.Clear                                        ' finished: nothing handled on the way counts as a failure
CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    On Error Resume Next
    For Each b In mBefore
        Set n = Again(b)
        If n Is Nothing Then
            bad = bad + 1
        ElseIf Not b.SameAs(n) Then
            bad = bad + 1
        End If
    Next b
    On Error GoTo 0
    ForgetLast
    If errNum <> 0 Then
        ReportError errNum, errTxt, title
    ElseIf bad > 0 Then
        MsgBox "Most of '" & Mid$(title, 6) & "' was taken back, but some cells are not exactly as they were. " & _
               "Please check them, or close the workbook without saving to go back to the saved version.", vbExclamation, title
    End If
End Sub

' "" when the sheet can be written to; otherwise why not.
Private Function Unreachable(ByVal b As clsUndoBlock) As String
    Dim nm As String
    On Error Resume Next
    nm = b.HomeSheet.name
    If Err.Number <> 0 Then
        Unreachable = "the worksheet or its workbook is no longer open."
    ElseIf b.HomeSheet.ProtectContents Then
        Unreachable = "the worksheet '" & nm & "' is protected."
    End If
End Function

' ----------------------------------------------------------------------------
'  Colors as text, shared by clsUndoBlock and modCopyStyles
' ----------------------------------------------------------------------------

' A font, fill or border color: automatic, a theme color with its tint, or a fixed color.
Public Function ColorAsText(ByVal o As Object, ByVal isOne As Boolean) As Variant
    Dim ci As Variant, th As Variant, col As Variant
    ColorAsText = Null
    ci = o.ColorIndex
    col = o.color
    If IsNull(ci) Or IsNull(col) Then Exit Function
    If ci = xlColorIndexAutomatic Then ColorAsText = "A": Exit Function
    th = 0
    On Error Resume Next                             ' no theme color is an error, not a zero
    th = o.ThemeColor
    On Error GoTo 0
    If IsNull(th) Then Exit Function
    If th > 0 Then
        If IsNull(o.TintAndShade) Then Exit Function
        ColorAsText = "T" & th & ";" & Trim$(Str$(Round(o.TintAndShade, 4)))
    Else
        ' Some objects answer 0 (black) instead of Null when the colors differ.
        If col = 0 And Not isOne Then Exit Function
        ColorAsText = "C" & CStr(CLng(col))
    End If
End Function

Public Sub SetColorFromText(ByVal o As Object, ByVal v As String)
    Dim parts As Variant
    Select Case Left$(v, 1)
        Case "A": o.ColorIndex = xlColorIndexAutomatic
        Case "T"
            parts = Split(Mid$(v, 2), ";")
            o.ThemeColor = CLng(parts(0))
            o.TintAndShade = Val(parts(1))
        Case "C": o.color = CLng(Mid$(v, 2))
    End Select
End Sub

' For the checks: what Undo would take back, "" when nothing.
Public Function UndoTitle() As String
    If modXLEdgeHelpers.FromCell() Then Exit Function
    UndoTitle = mTitle
End Function
