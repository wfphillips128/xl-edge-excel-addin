VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmProblems
   Caption         =   "Formula Problems"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmProblems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  Formula Problems pane. Shown modeless (modProblems.ShowFormulaProblems), so
'  the user can fix a cell and press Scan again without closing it.
'  Controls are created at run time (no designer file). The scan itself is in
'  modProblems; this form only collects the choices and shows the list.
' ----------------------------------------------------------------------------
Private chkErrors  As MSForms.CheckBox
Private chkIncons  As MSForms.CheckBox
Private chkHard    As MSForms.CheckBox
Private chkExt     As MSForms.CheckBox
Private chkText    As MSForms.CheckBox
Private optSheet   As MSForms.OptionButton
Private optBook    As MSForms.OptionButton
Private lblCount   As MSForms.label
Private WithEvents lstResults As MSForms.ListBox
Attribute lstResults.VB_VarHelpID = -1
Private WithEvents cmdScan As MSForms.CommandButton
Attribute cmdScan.VB_VarHelpID = -1
Private WithEvents cmdClose As MSForms.CommandButton
Attribute cmdClose.VB_VarHelpID = -1

Private mBook As String            ' the workbook the list belongs to

Private Sub UserForm_Initialize()
    Me.caption = "Formula Problems"
    Me.width = 700
    Me.Height = 440

    Dim saved As Long
    saved = CLng(GetSetting("XL Edge", "Problems", "Rules", CStr(modProblems.RULE_ALL)))

    Set chkErrors = AddCheck("chkErrors", "Error values", 12, 10, saved And modProblems.RULE_ERRORS)
    Set chkIncons = AddCheck("chkIncons", "Inconsistent formulas", 112, 10, saved And modProblems.RULE_INCONSISTENT)
    Set chkHard = AddCheck("chkHard", "Hard-coded numbers", 252, 10, saved And modProblems.RULE_HARDCODED)
    Set chkExt = AddCheck("chkExt", "External links", 386, 10, saved And modProblems.RULE_EXTERNAL)
    Set chkText = AddCheck("chkText", "Numbers stored as text", 490, 10, saved And modProblems.RULE_TEXTNUMBER)

    Set optSheet = Me.Controls.Add("Forms.OptionButton.1", "optSheet", True)
    With optSheet
        .caption = "This sheet": .Left = 12: .top = 34: .width = 90: .Height = 18: .value = True
    End With
    Set optBook = Me.Controls.Add("Forms.OptionButton.1", "optBook", True)
    With optBook
        .caption = "Whole workbook": .Left = 112: .top = 34: .width = 110: .Height = 18
    End With

    Set cmdScan = Me.Controls.Add("Forms.CommandButton.1", "cmdScan", True)
    With cmdScan
        .caption = "Scan": .Left = 252: .top = 31: .width = 80: .Height = 22: .Default = True
    End With

    Set lblCount = Me.Controls.Add("Forms.Label.1", "lblCount", True)
    With lblCount
        .Left = 344: .top = 36: .width = 330: .Height = 16
        .caption = "Choose what to look for, then Scan. Double-click a row to go to the cell."
    End With

    Set lstResults = Me.Controls.Add("Forms.ListBox.1", "lstResults", True)
    With lstResults
        .Left = 12: .top = 60: .width = 668: .Height = 312
        .ColumnCount = 4
        .ColumnWidths = "110 pt;110 pt;56 pt;380 pt"
        .ColumnHeads = False
    End With

    Set cmdClose = Me.Controls.Add("Forms.CommandButton.1", "cmdClose", True)
    With cmdClose
        .caption = "Close": .Left = 600: .top = 380: .width = 80: .Height = 22: .Cancel = True
    End With
End Sub

Private Function AddCheck(ByVal nm As String, ByVal caption As String, ByVal leftPos As Single, _
                          ByVal topPos As Single, ByVal checked As Long) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = Me.Controls.Add("Forms.CheckBox.1", nm, True)
    With c
        .caption = caption: .Left = leftPos: .top = topPos: .width = 130: .Height = 18
        .value = (checked <> 0)
    End With
    Set AddCheck = c
End Function

Private Function SelectedRules() As Long
    Dim r As Long
    If chkErrors.value Then r = r Or modProblems.RULE_ERRORS
    If chkIncons.value Then r = r Or modProblems.RULE_INCONSISTENT
    If chkHard.value Then r = r Or modProblems.RULE_HARDCODED
    If chkExt.value Then r = r Or modProblems.RULE_EXTERNAL
    If chkText.value Then r = r Or modProblems.RULE_TEXTNUMBER
    SelectedRules = r
End Function

Private Sub cmdScan_Click()
    On Error GoTo Failed
    If ActiveWorkbook Is Nothing Then Exit Sub
    Dim rules As Long, n As Long, t As Double
    rules = SelectedRules()
    If rules = 0 Then
        lblCount.caption = "Tick at least one kind of problem."
        Exit Sub
    End If
    SaveSetting "XL Edge", "Problems", "Rules", CStr(rules)
    mBook = ActiveWorkbook.name
    lblCount.caption = "Scanning..."
    DoEvents
    t = Timer
    Application.Cursor = xlWait
    If optSheet.value Then
        n = modProblems.ScanWorkbook(ActiveWorkbook, ActiveSheet.name, rules)
    Else
        n = modProblems.ScanWorkbook(ActiveWorkbook, "", rules)
    End If
    Application.Cursor = xlDefault
    lstResults.Clear
    If n > 0 Then lstResults.List = modProblems.ResultRows()
    lblCount.caption = IIf(n = 0, "No problems found", n & " problem" & IIf(n = 1, "", "s")) & _
                       IIf(modProblems.Truncated(), " (stopped at " & modProblems.MAX_RESULTS & ")", "") & _
                       " in " & mBook & " - " & Format$(Timer - t, "0.0") & "s"
    Exit Sub
Failed:
    Application.Cursor = xlDefault
    lblCount.caption = "Scan failed: " & Err.description
End Sub

' Go to the cell. The sheet column may say "(hidden)"; a hidden sheet cannot be selected.
Private Sub lstResults_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo Failed
    If lstResults.ListIndex < 0 Then Exit Sub
    Dim sh As String, addr As String
    sh = lstResults.List(lstResults.ListIndex, 1)
    addr = lstResults.List(lstResults.ListIndex, 2)
    If Right$(sh, 9) = " (hidden)" Then
        lblCount.caption = "That cell is on a hidden sheet (" & Left$(sh, Len(sh) - 9) & "!" & addr & "); unhide the sheet to go to it."
        Exit Sub
    End If
    Application.Goto Workbooks(mBook).Worksheets(sh).Range(addr), False
    Exit Sub
Failed:
    lblCount.caption = "Could not go to " & sh & "!" & addr & ": " & Err.description
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
