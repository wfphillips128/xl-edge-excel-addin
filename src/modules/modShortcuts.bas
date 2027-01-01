Attribute VB_Name = "modShortcuts"
' =============================================================================
' modShortcuts - which Ctrl-Shift key runs which XL Edge command.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' Each user chooses the keys in Settings > Shortcuts. They are kept as one line of text
' in tblConstants (SHORTCUT_KEYS), for example  NUMFMT=1;DATES=3;SCALE=;...
' An empty key means Off: that key stays Excel's own.
'
' The text is only ever compared with the fixed list below. It is never run as a macro
' name, so a damaged or edited settings file cannot make a key start something else.
' Text that does not make sense (no known command, a key used twice) gives the defaults.
' =============================================================================
Option Explicit
Option Private Module

Public Const SHORTCUT_COUNT As Long = 10
Public Const SHORTCUT_CHOICES As String = "123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"

Private mTaken As String                             ' the keys registered now, one character each

' code | default key | macro | name shown in Settings
Private Function Row(ByVal i As Long) As Variant
    Row = Split(Choose(i, _
        "NUMFMT|1|ToggleNumberFormats2|Toggle Number Formats", _
        "DATES|3|ToggleDateFormats2|Toggle Date Formats", _
        "FILLRIGHT|R|FillRight2|Fill Formulas to Right", _
        "FILLDOWN|D|FillDown2|Fill Formula Down", _
        "FORMULABAR|U|ToggleFormulaBar2|Expand and Collapse Formula Bar", _
        "SCALE||ToggleNumberScale2|Toggle Number Scale", _
        "FONTSIZE||ToggleFontSize2|Toggle Font Size", _
        "FONTS||ToggleFonts2|Toggle Fonts", _
        "FONTCOLOR||ToggleFontColors2|Toggle Font Colors", _
        "FILLCOLOR||ToggleFillColors2|Toggle Fill Colors"), "|")
End Function

Public Function ShortcutName(ByVal i As Long) As String
    ShortcutName = Row(i)(3)
End Function

' The keys, 1 to SHORTCUT_COUNT, "" = Off.
Public Function DefaultShortcutKeys() As Variant
    Dim k() As String, i As Long
    ReDim k(1 To SHORTCUT_COUNT)
    For i = 1 To SHORTCUT_COUNT
        k(i) = Row(i)(1)
    Next i
    DefaultShortcutKeys = k
End Function

Public Function ParseShortcutKeys(ByVal stored As String) As Variant
    Dim k() As String, part As Variant, eq As Long, i As Long, known As Long, used As String, c As String
    ReDim k(1 To SHORTCUT_COUNT)
    For Each part In Split(UCase$(stored), ";")
        eq = InStr(part, "=")
        If eq > 1 Then
            For i = 1 To SHORTCUT_COUNT
                If Trim$(Left$(part, eq - 1)) = Row(i)(0) Then
                    known = known + 1
                    c = Trim$(Mid$(part, eq + 1))
                    If Len(c) > 0 Then
                        If Len(c) > 1 Or InStr(SHORTCUT_CHOICES, c) = 0 Or InStr(used, c) > 0 Then GoTo Damaged
                        used = used & c
                        k(i) = c
                    End If
                End If
            Next i
        End If
    Next part
    If known = 0 Then GoTo Damaged
    ParseShortcutKeys = k
    Exit Function
Damaged:
    ParseShortcutKeys = DefaultShortcutKeys()
End Function

Public Function ShortcutKeysText(ByVal keys As Variant) As String
    Dim i As Long, s As String
    For i = 1 To SHORTCUT_COUNT
        s = s & IIf(i > 1, ";", "") & Row(i)(0) & "=" & keys(i)
    Next i
    ShortcutKeysText = s
End Function

Private Function ChosenKeys() As Variant
    On Error GoTo Defaults                           ' storage not reachable
    ChosenKeys = ParseShortcutKeys(AddInStorage.SHORTCUT_KEYS)
    Exit Function
Defaults:
    ChosenKeys = DefaultShortcutKeys()
End Function

' The name of the command that uses a key twice, "" when every key is used once.
Public Function ShortcutClash(ByVal keys As Variant) As String
    Dim i As Long, j As Long
    For i = 1 To SHORTCUT_COUNT
        For j = i + 1 To SHORTCUT_COUNT
            If Len(keys(i)) > 0 And keys(i) = keys(j) Then
                ShortcutClash = "Ctrl-Shift-" & keys(i) & " is chosen twice: " & ShortcutName(i) & " and " & ShortcutName(j) & "."
                Exit Function
            End If
        Next j
    Next i
End Function

' What Excel itself does with Ctrl-Shift and this key, "" where it has no use worth a warning.
Public Function ExcelsOwnUse(ByVal key As String) As String
    Select Case key
        Case "1": ExcelsOwnUse = "number format, 2 decimals"
        Case "2": ExcelsOwnUse = "time format"
        Case "3": ExcelsOwnUse = "date format"
        Case "4": ExcelsOwnUse = "currency format"
        Case "5": ExcelsOwnUse = "percent format"
        Case "6": ExcelsOwnUse = "scientific format"
        Case "7": ExcelsOwnUse = "outline border"
        Case "8": ExcelsOwnUse = "select the current region"
        Case "9": ExcelsOwnUse = "unhide rows"
        Case "A": ExcelsOwnUse = "insert a function's arguments"
        Case "F", "P": ExcelsOwnUse = "Format Cells, Font tab"
        Case "G": ExcelsOwnUse = "workbook statistics"
        Case "L": ExcelsOwnUse = "filter on or off"
        Case "O": ExcelsOwnUse = "select cells with notes"
        Case "T": ExcelsOwnUse = "table total row on or off"
        Case "U": ExcelsOwnUse = "expand the formula bar"
        Case "V": ExcelsOwnUse = "paste values"
    End Select
End Function

' ----------------------------------------------------------------------------
'  Registering the keys
' ----------------------------------------------------------------------------
Public Sub TakeShortcutKeys()
    Dim k As Variant, i As Long
    ReleaseShortcutKeys
    k = ChosenKeys()
    On Error Resume Next
    For i = 1 To SHORTCUT_COUNT
        If Len(k(i)) > 0 Then
            Application.OnKey "+^" & k(i), modXLEdgeHelpers.QualifiedMacro(Row(i)(2))
            mTaken = mTaken & k(i)
        End If
    Next i
End Sub

' Hands back every key XL Edge took. Excel cannot be asked which keys those are, and VBA forgets
' mTaken after an unhandled error; the chosen keys are then the best answer.
Public Sub ReleaseShortcutKeys()
    Dim i As Long
    NoteKeysInUse
    On Error Resume Next
    For i = 1 To Len(mTaken)
        Application.OnKey "+^" & Mid$(mTaken, i, 1)
    Next i
    mTaken = ""
End Sub

' Call before the chosen keys change, so that the old ones can still be handed back.
Public Sub NoteKeysInUse()
    If Len(mTaken) = 0 Then If modFinancial_Standards.XLEdgeShortcutsActive() Then mTaken = Join(ChosenKeys(), "")
End Sub

' For the support text: "1 Toggle Number Formats, 3 Toggle Date Formats, ..."
Public Function ShortcutsInUse() As String
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim k As Variant, i As Long, s As String
    k = ChosenKeys()
    For i = 1 To SHORTCUT_COUNT
        If Len(k(i)) > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & k(i) & " " & ShortcutName(i)
    Next i
    ShortcutsInUse = s
End Function

' For the checks.
Public Function KeysTaken() As String
    If modXLEdgeHelpers.FromCell() Then Exit Function
    KeysTaken = mTaken
End Function
