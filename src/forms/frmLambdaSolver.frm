VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLambdaSolver
   Caption         =   "LAMBDA Solver"
   ClientHeight    =   6400
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6900
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmLambdaSolver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  LAMBDA Solver: the model dialog. Laid out the way people who know Excel's
'  Solver expect (objective, goal, variable cells, constraints, method), in
'  XL Edge's own flat style. Controls are created in code (no designer file).
'  The form only edits modSolverUI.gModel; when it needs something done (a
'  range picked, a constraint edited, the options, a solve) it records the
'  request in modSolverUI.gAction and hides, and modSolverUI does it.
' ----------------------------------------------------------------------------
Private txtObjective As MSForms.TextBox
Private WithEvents optMax As MSForms.OptionButton
Private WithEvents optMin As MSForms.OptionButton
Private WithEvents optValue As MSForms.OptionButton
Private txtValue As MSForms.TextBox
Private txtChanging As MSForms.TextBox
Private WithEvents lstCons As MSForms.ListBox
Private chkNonNeg As MSForms.CheckBox
Private WithEvents cboMethod As MSForms.ComboBox
Private lblDesc As MSForms.label
Private WithEvents fraDesc As MSForms.Frame
Private WithEvents cmdEscape As MSForms.CommandButton
Private mButtons As Collection
Private mPick As String

Private Sub UserForm_Initialize()
    Dim lbl As MSForms.label
    Me.caption = modSolverUI.SOLVER_TITLE
    Me.width = 472
    Me.Height = 486
    modModernUI.StyleForm Me
    Set mButtons = New Collection
    mPick = ChrW$(&H2191)                            ' upwards arrow: "pick from the sheet"

    modModernUI.AddLabel Me, "lblObjective", "Set Objective:", 16, 17, 92, 16
    Set txtObjective = modModernUI.AddText(Me, "txtObjective", 110, 14, 302)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "pickobj", mPick, 418, 14, 26, 20)

    modModernUI.AddLabel Me, "lblTo", "To:", 16, 46, 40, 16
    Set optMax = modModernUI.AddOption(Me, "optMax", "Max", 110, 44, 52, "goal")
    Set optMin = modModernUI.AddOption(Me, "optMin", "Min", 166, 44, 52, "goal")
    Set optValue = modModernUI.AddOption(Me, "optValue", "Value Of:", 222, 44, 72, "goal")
    Set txtValue = modModernUI.AddText(Me, "txtValue", 296, 43, 116)

    modModernUI.AddLabel Me, "lblChanging", "By Changing Variable Cells:", 16, 76, 220, 16
    Set txtChanging = modModernUI.AddText(Me, "txtChanging", 16, 94, 396)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "pickvar", mPick, 418, 94, 26, 20)

    modModernUI.AddLabel Me, "lblCons", "Subject to the Constraints:", 16, 126, 220, 16
    Set lstCons = modModernUI.AddList(Me, "lstCons", 16, 144, 336, 118)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "add", "Add", 362, 144, 82)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "change", "Change", 362, 170, 82)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "delete", "Delete", 362, 196, 82)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "reset", "Reset All", 362, 240, 82)

    Set chkNonNeg = modModernUI.AddCheck(Me, "chkNonNeg", "Make Unconstrained Variables Non-Negative", 16, 270, 336)

    modModernUI.AddLabel Me, "lblMethod", "Select a Solving Method:", 16, 301, 130, 16
    Set cboMethod = modModernUI.AddCombo(Me, "cboMethod", 150, 298, 202, _
                                         Array("Smooth Nonlinear", "Simplex LP", "Evolutionary", "Nelder-Mead"))
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "options", "Options", 362, 297, 82)

    Set fraDesc = modModernUI.AddPanel(Me, "fraDesc", 16, 330, 428, 88, True)
    Set lbl = modModernUI.AddLabel(fraDesc, "lblDescHead", "Solving Method", 8, 6, 200, 14, False, True)
    Set lblDesc = modModernUI.AddLabel(fraDesc, "lblDesc", "", 8, 24, 410, 60)

    modModernUI.AddLabel Me, "lblLib", "Solver LAMBDA library " & modSolverLib.SOLVER_LIBRARY_VERSION, _
                         16, 434, 200, 14, True
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "solve", "Solve", 280, 428, 78, 24, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "close", "Close", 366, 428, 78, 24)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
End Sub

' Fill every box from modSolverUI.gModel.
Public Sub LoadModel()
    txtObjective.Text = gModel.Objective
    Select Case gModel.Goal
        Case 2: optMin.value = True
        Case 3: optValue.value = True
        Case Else: optMax.value = True
    End Select
    txtValue.Text = IIf(gModel.Goal = 3, CStr(gModel.ValueOf), "0")
    txtChanging.Text = gModel.Changing
    chkNonNeg.value = gModel.NonNeg
    Select Case gModel.Method
        Case METHOD_LP: cboMethod.ListIndex = 1
        Case METHOD_EVOLUTIONARY: cboMethod.ListIndex = 2
        Case METHOD_NELDERMEAD: cboMethod.ListIndex = 3
        Case Else: cboMethod.ListIndex = 0
    End Select
    GoalChanged
    MethodChanged
    RefreshConstraints
End Sub

Public Sub RefreshConstraints()
    Dim i As Long
    lstCons.Clear
    For i = 1 To gModel.NCon
        lstCons.AddItem modSolverModel.ConText(gModel.Cons(i))
    Next i
End Sub

' A range picked on the sheet, for the box that asked for it.
Public Sub SetPicked(ByVal what As String, ByVal ref As String)
    Select Case what
        Case "objective": txtObjective.Text = ref
        Case "changing": txtChanging.Text = ref
    End Select
    SaveFields
End Sub

' Copy the boxes back into gModel. The "value of" target is checked on Solve.
Private Sub SaveFields()
    Dim v As Double
    gModel.Objective = Trim$(txtObjective.Text)
    gModel.Goal = IIf(optMin.value, 2, IIf(optValue.value, 3, 1))
    If modModernUI.ReadNumber(txtValue.Text, v) Then gModel.ValueOf = v
    gModel.Changing = Trim$(txtChanging.Text)
    gModel.NonNeg = chkNonNeg.value
    Select Case cboMethod.ListIndex
        Case 1: gModel.Method = METHOD_LP
        Case 2: gModel.Method = METHOD_EVOLUTIONARY
        Case 3: gModel.Method = METHOD_NELDERMEAD
        Case Else: gModel.Method = METHOD_NONLINEAR
    End Select
End Sub

Private Sub Leave(ByVal action As String)
    SaveFields
    modSolverUI.gAction = action
    Me.Hide
End Sub

Private Sub AskPick(ByVal what As String, ByVal prompt As String, ByVal current As String)
    modSolverUI.gPickWhat = what
    modSolverUI.gPickPrompt = prompt
    modSolverUI.gPickDefault = current
    Leave "pick"
End Sub

' Called by every flat button (clsFlatButton).
Public Sub OnFlatButton(ByVal key As String)
    Dim v As Double
    SaveFields
    Select Case key
        Case "pickobj"
            AskPick "objective", "Select the objective cell: the one formula to maximize, minimize or set.", txtObjective.Text
        Case "pickvar"
            AskPick "changing", "Select the variable cells: the inputs the solver may change." & vbCrLf & _
                                "Hold Ctrl to select more than one block.", txtChanging.Text
        Case "add"
            Leave "addcon"
        Case "change"
            If lstCons.ListIndex < 0 Then
                MsgBox "Select a constraint in the list first.", vbInformation, modSolverUI.SOLVER_TITLE
            Else
                modSolverUI.gConIndex = lstCons.ListIndex + 1
                Leave "changecon"
            End If
        Case "delete"
            If lstCons.ListIndex >= 0 Then
                modSolverModel.DeleteConstraint gModel, lstCons.ListIndex + 1
                RefreshConstraints
            End If
        Case "reset"
            If MsgBox("Clear the objective, the variable cells and every constraint, and put the " & _
                      "options back to their defaults?", vbOKCancel + vbQuestion, modSolverUI.SOLVER_TITLE) = vbOK Then
                modSolverModel.DefaultModel gModel
                LoadModel
            End If
        Case "options"
            Leave "options"
        Case "solve"
            If optValue.value And Not modModernUI.ReadNumber(txtValue.Text, v) Then
                MsgBox "Type the number the objective should equal in the Value Of box.", _
                       vbExclamation, modSolverUI.SOLVER_TITLE
                txtValue.SetFocus
            Else
                Leave "solve"
            End If
        Case "close"
            Leave "close"
    End Select
End Sub

Private Sub GoalChanged()
    txtValue.Enabled = optValue.value
    txtValue.BackColor = IIf(optValue.value, modModernUI.UI_BACK, modModernUI.UI_PANEL)
End Sub

Private Sub MethodChanged()
    Dim s As String
    Select Case cboMethod.ListIndex
        Case 1
            s = "Simplex LP (two-phase bounded simplex; branch and bound for integer and binary " & _
                "variables). For linear problems: finds the global optimum."
        Case 2
            s = "Evolutionary (differential evolution, then a local polish). For non-smooth problems: " & _
                "finds a good solution, not necessarily the best. Needs bounds on every variable."
        Case 3
            s = "Nelder-Mead (derivative-free simplex search). For small non-smooth problems: " & _
                "finds a local optimum."
        Case Else
            s = "Smooth Nonlinear (augmented Lagrangian with quasi-Newton steps). For smooth nonlinear " & _
                "problems: finds a local optimum. Use Smooth Nonlinear where Excel Solver would use " & _
                "GRG Nonlinear."
    End Select
    lblDesc.caption = s
End Sub

Private Sub optMax_Click()
    GoalChanged
End Sub

Private Sub optMin_Click()
    GoalChanged
End Sub

Private Sub optValue_Click()
    GoalChanged
End Sub

Private Sub cboMethod_Change()
    MethodChanged
End Sub

Private Sub lstCons_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    OnFlatButton "change"
End Sub

Private Sub cmdEscape_Click()
    Leave "close"
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then           ' the X: same as Close, and keep the form
        Cancel = True
        Leave "close"
    End If
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub fraDesc_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub
