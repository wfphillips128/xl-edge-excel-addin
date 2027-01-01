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
Private WithEvents cmdEnter As MSForms.CommandButton
Attribute cmdEnter.VB_VarHelpID = -1
Private WithEvents cmdEscape As MSForms.CommandButton
Attribute cmdEscape.VB_VarHelpID = -1
Private mButtons   As Collection

Private mBook As String            ' the workbook the list belongs to

Private Sub UserForm_Initialize()
    Dim saved As Long
    Me.caption = "Formula Problems"
    Me.width = 692 + (Me.width - Me.InsideWidth)
    Me.Height = 412 + (Me.Height - Me.InsideHeight)
    modModernUI.StyleForm Me
    Set mButtons = New Collection

    saved = CLng(GetSetting("XL Edge", "Problems", "Rules", CStr(modProblems.RULE_ALL)))
    Set chkErrors = AddRule("chkErrors", "Error values", 12, 92, saved And modProblems.RULE_ERRORS)
    Set chkIncons = AddRule("chkIncons", "Inconsistent formulas", 112, 132, saved And modProblems.RULE_INCONSISTENT)
    Set chkHard = AddRule("chkHard", "Hard-coded numbers", 252, 128, saved And modProblems.RULE_HARDCODED)
    Set chkExt = AddRule("chkExt", "External links", 388, 96, saved And modProblems.RULE_EXTERNAL)
    Set chkText = AddRule("chkText", "Numbers stored as text", 492, 150, saved And modProblems.RULE_TEXTNUMBER)

    Set optSheet = modModernUI.AddOption(Me, "optSheet", "This sheet", 12, 35, 90, "scope")
    optSheet.value = True
    Set optBook = modModernUI.AddOption(Me, "optBook", "Whole workbook", 112, 35, 120, "scope")
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "scan", "Scan", 252, 32, 80, 24, True)
    Set lblCount = modModernUI.AddLabel(Me, "lblCount", "Choose what to look for, then Scan. Double-click a row to go to the cell.", _
                                        344, 38, 336, 16, True)

    Set lstResults = modModernUI.AddList(Me, "lstResults", 12, 64, 668, 308)
    lstResults.ColumnCount = 4
    lstResults.ColumnWidths = "110 pt;110 pt;56 pt;380 pt"

    mButtons.Add modModernUI.AddFlatButton(Me, Me, "close", "Close", 600, 380, 80, 24)
    Set cmdEnter = modModernUI.AddEnterButton(Me)          ' Enter = Scan
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
End Sub

Private Function AddRule(ByVal nm As String, ByVal caption As String, ByVal l As Single, ByVal w As Single, _
                         ByVal checked As Long) As MSForms.CheckBox
    Set AddRule = modModernUI.AddCheck(Me, nm, caption, l, 10, w)
    AddRule.value = (checked <> 0)
End Function

Public Sub OnFlatButton(ByVal key As String)
    If key = "scan" Then Scan Else Unload Me
End Sub

Private Sub cmdEnter_Click()
    Scan
End Sub

Private Sub cmdEscape_Click()
    Unload Me
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Function SelectedRules() As Long
    Dim r As Long
    If chkErrors.value Then r = r Or modProblems.RULE_ERRORS
    If chkIncons.value Then r = r Or modProblems.RULE_INCONSISTENT
    If chkHard.value Then r = r Or modProblems.RULE_HARDCODED
    If chkExt.value Then r = r Or modProblems.RULE_EXTERNAL
    If chkText.value Then r = r Or modProblems.RULE_TEXTNUMBER
    SelectedRules = r
End Function

Private Sub Scan()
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
