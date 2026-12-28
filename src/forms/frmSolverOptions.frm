VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSolverOptions
   Caption         =   "LAMBDA Solver Options"
   ClientHeight    =   5000
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   5400
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmSolverOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  LAMBDA Solver: options, on three flat tabs (All Methods, Smooth Nonlinear,
'  Evolutionary). Reads and writes modSolverUI.gModel; OK checks every box
'  first and changes nothing if one is wrong.
' ----------------------------------------------------------------------------
Private txtPrecision As MSForms.TextBox
Private chkScaling As MSForms.CheckBox
Private chkIgnoreInt As MSForms.CheckBox
Private txtIntTol As MSForms.TextBox
Private txtMaxSub As MSForms.TextBox
Private txtMaxFeas As MSForms.TextBox
Private txtIter As MSForms.TextBox
Private txtConv As MSForms.TextBox
Private optForward As MSForms.OptionButton
Private optCentral As MSForms.OptionButton
Private chkMultistart As MSForms.CheckBox
Private txtMutation As MSForms.TextBox
Private txtPop As MSForms.TextBox
Private txtSeed As MSForms.TextBox
Private txtNoImprove As MSForms.TextBox
Private chkBounds As MSForms.CheckBox
Private WithEvents fraAll As MSForms.Frame
Private WithEvents fraSmooth As MSForms.Frame
Private WithEvents fraEvo As MSForms.Frame
Private lblTabLine As MSForms.label
Private WithEvents cmdEscape As MSForms.CommandButton
Private mButtons As Collection
Private mTabs(0 To 2) As clsFlatButton

Private Const FIELD_X As Single = 196
Private Const FIELD_W As Single = 90

Private Sub UserForm_Initialize()
    Dim i As Long, caps As Variant
    Me.width = 376
    Me.Height = 372
    modModernUI.StyleForm Me
    Set mButtons = New Collection

    caps = Array("All Methods", "Smooth Nonlinear", "Evolutionary")
    For i = 0 To 2
        Set mTabs(i) = modModernUI.AddFlatButton(Me, Me, "tab" & i, CStr(caps(i)), 12 + i * 112, 10, 108, 24)
        mButtons.Add mTabs(i)
    Next i
    Set lblTabLine = modModernUI.AddLabel(Me, "lblTabLine", "", 12, 34, 108, 3)
    lblTabLine.BackStyle = 1
    lblTabLine.BackColor = modModernUI.UI_ACCENT

    ' --- All Methods
    Set fraAll = modModernUI.AddPanel(Me, "fraAll", 12, 44, 344, 240)
    modModernUI.AddLabel fraAll, "lblPrec", "Constraint Precision:", 8, 10, 180, 16
    Set txtPrecision = modModernUI.AddText(fraAll, "txtPrecision", FIELD_X, 8, FIELD_W)
    Set chkScaling = modModernUI.AddCheck(fraAll, "chkScaling", "Use Automatic Scaling", 8, 32, 300)
    modModernUI.AddLabel fraAll, "lblIntHead", "Integer Constraints", 8, 60, 200, 16, False, True
    Set chkIgnoreInt = modModernUI.AddCheck(fraAll, "chkIgnoreInt", "Ignore Integer Constraints", 8, 78, 300)
    modModernUI.AddLabel fraAll, "lblIntTol", "Integer Optimality (%):", 8, 102, 180, 16
    Set txtIntTol = modModernUI.AddText(fraAll, "txtIntTol", FIELD_X, 100, FIELD_W)
    modModernUI.AddLabel fraAll, "lblLimHead", "Solving Limits", 8, 130, 200, 16, False, True
    modModernUI.AddLabel fraAll, "lblMaxSub", "Max Subproblems:", 8, 150, 180, 16
    Set txtMaxSub = modModernUI.AddText(fraAll, "txtMaxSub", FIELD_X, 148, FIELD_W)
    modModernUI.AddLabel fraAll, "lblMaxFeas", "Max Feasible Solutions:", 8, 174, 180, 16
    Set txtMaxFeas = modModernUI.AddText(fraAll, "txtMaxFeas", FIELD_X, 172, FIELD_W)
    modModernUI.AddLabel fraAll, "lblIter", "Iterations:", 8, 198, 180, 16
    Set txtIter = modModernUI.AddText(fraAll, "txtIter", FIELD_X, 196, FIELD_W)
    modModernUI.AddLabel fraAll, "lblAllNote", "A blank box means no limit, or the method's own default.", _
                         8, 222, 330, 16, True

    ' --- Smooth Nonlinear
    Set fraSmooth = modModernUI.AddPanel(Me, "fraSmooth", 12, 44, 344, 240)
    modModernUI.AddLabel fraSmooth, "lblConv", "Convergence:", 8, 10, 180, 16
    Set txtConv = modModernUI.AddText(fraSmooth, "txtConv", FIELD_X, 8, FIELD_W)
    modModernUI.AddLabel fraSmooth, "lblDrv", "Derivatives:", 8, 36, 180, 16
    Set optForward = modModernUI.AddOption(fraSmooth, "optForward", "Forward", FIELD_X, 34, 70, "drv")
    Set optCentral = modModernUI.AddOption(fraSmooth, "optCentral", "Central", FIELD_X + 72, 34, 70, "drv")
    modModernUI.AddLabel fraSmooth, "lblMsHead", "Multistart", 8, 64, 200, 16, False, True
    Set chkMultistart = modModernUI.AddCheck(fraSmooth, "chkMultistart", "Use Multistart", 8, 82, 300)
    modModernUI.AddLabel fraSmooth, "lblMsNote", _
        "Multistart runs the solve from several starting points, using the Population Size and " & _
        "Random Seed on the Evolutionary tab, and keeps the best. It needs bounds on every " & _
        "variable while Require Bounds is ticked.", 8, 106, 326, 60, True

    ' --- Evolutionary
    Set fraEvo = modModernUI.AddPanel(Me, "fraEvo", 12, 44, 344, 240)
    modModernUI.AddLabel fraEvo, "lblMut", "Mutation Rate:", 8, 10, 180, 16
    Set txtMutation = modModernUI.AddText(fraEvo, "txtMutation", FIELD_X, 8, FIELD_W)
    modModernUI.AddLabel fraEvo, "lblPop", "Population Size:", 8, 34, 180, 16
    Set txtPop = modModernUI.AddText(fraEvo, "txtPop", FIELD_X, 32, FIELD_W)
    modModernUI.AddLabel fraEvo, "lblSeed", "Random Seed:", 8, 58, 180, 16
    Set txtSeed = modModernUI.AddText(fraEvo, "txtSeed", FIELD_X, 56, FIELD_W)
    modModernUI.AddLabel fraEvo, "lblMni", "Generations without Improvement:", 8, 82, 186, 16
    Set txtNoImprove = modModernUI.AddText(fraEvo, "txtNoImprove", FIELD_X, 80, FIELD_W)
    Set chkBounds = modModernUI.AddCheck(fraEvo, "chkBounds", "Require Bounds on Variables", 8, 106, 300)
    modModernUI.AddLabel fraEvo, "lblEvoNote", _
        "Random Seed 0 uses a fixed default seed, so the same model gives the same answer every " & _
        "time it is solved.", 8, 132, 326, 44, True

    mButtons.Add modModernUI.AddFlatButton(Me, Me, "ok", "OK", 196, 296, 76, 24, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "cancel", "Cancel", 280, 296, 76, 24)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
    ShowTab 0
End Sub

Private Sub ShowTab(ByVal idx As Long)
    fraAll.Visible = (idx = 0)
    fraSmooth.Visible = (idx = 1)
    fraEvo.Visible = (idx = 2)
    lblTabLine.Left = mTabs(idx).LabelControl.Left
End Sub

Private Function Blank0(ByVal v As Double) As String
    If v = 0 Then Blank0 = "" Else Blank0 = CStr(v)
End Function

Public Sub LoadFields()
    txtPrecision.Text = CStr(gModel.Precision)
    chkScaling.value = gModel.Scaling
    chkIgnoreInt.value = gModel.IgnoreInteger
    txtIntTol.Text = CStr(gModel.IntTolPct)
    txtMaxSub.Text = Blank0(gModel.MaxSub)
    txtMaxFeas.Text = Blank0(gModel.MaxFeasible)
    txtIter.Text = Blank0(gModel.MaxIter)
    txtConv.Text = CStr(gModel.Convergence)
    If gModel.Central Then optCentral.value = True Else optForward.value = True
    chkMultistart.value = gModel.Multistart
    txtMutation.Text = CStr(gModel.MutationRate)
    txtPop.Text = CStr(gModel.PopSize)
    txtSeed.Text = CStr(gModel.Seed)
    txtNoImprove.Text = CStr(gModel.MaxNoImprove)
    chkBounds.value = gModel.RequireBounds
End Sub

' Read one box. lo/hi limit it; whole = a whole number; blankOK = may be empty
' (reads as 0). On a problem: says so, shows the box, and returns False.
Private Function Field(ByVal tb As MSForms.TextBox, ByVal tabIdx As Long, ByVal fieldName As String, _
                       ByVal lo As Double, ByVal hi As Double, ByVal whole As Boolean, _
                       ByVal blankOK As Boolean, ByRef v As Double) As Boolean
    Dim ok As Boolean
    v = 0
    If Len(Trim$(tb.Text)) = 0 Then
        ok = blankOK
    ElseIf modModernUI.ReadNumber(tb.Text, v) Then
        ok = (v >= lo And v <= hi)
        If ok And whole Then ok = (v = Int(v))
    End If
    If Not ok Then
        ShowTab tabIdx
        MsgBox fieldName & " must be " & IIf(whole, "a whole number", "a number") & " from " & lo & " to " & hi & _
               IIf(blankOK, ", or blank", "") & ".", vbExclamation, modSolverUI.SOLVER_TITLE
        tb.SetFocus
    End If
    Field = ok
End Function

Private Function SaveFields() As Boolean
    Dim pre As Double, tol As Double, nSub As Double, feas As Double, itr As Double
    Dim cvg As Double, mut As Double, pop As Double, sd As Double, mni As Double
    If Not Field(txtPrecision, 0, "Constraint Precision", 1E-12, 0.1, False, False, pre) Then Exit Function
    If Not Field(txtIntTol, 0, "Integer Optimality", 0, 100, False, False, tol) Then Exit Function
    If Not Field(txtMaxSub, 0, "Max Subproblems", 1, 1000000, True, True, nSub) Then Exit Function
    If Not Field(txtMaxFeas, 0, "Max Feasible Solutions", 1, 1000000, True, True, feas) Then Exit Function
    If Not Field(txtIter, 0, "Iterations", 1, 1000000, True, True, itr) Then Exit Function
    If Not Field(txtConv, 1, "Convergence", 1E-12, 0.1, False, False, cvg) Then Exit Function
    If Not Field(txtMutation, 2, "Mutation Rate", 0, 1, False, False, mut) Then Exit Function
    If Not Field(txtPop, 2, "Population Size", 4, 10000, True, False, pop) Then Exit Function
    If Not Field(txtSeed, 2, "Random Seed", 0, 2147483646, True, False, sd) Then Exit Function
    If Not Field(txtNoImprove, 2, "Generations without Improvement", 1, 100000, True, False, mni) Then Exit Function

    gModel.Precision = pre
    gModel.Scaling = chkScaling.value
    gModel.IgnoreInteger = chkIgnoreInt.value
    gModel.IntTolPct = tol
    gModel.MaxSub = CLng(nSub)
    gModel.MaxFeasible = CLng(feas)
    gModel.MaxIter = CLng(itr)
    gModel.Convergence = cvg
    gModel.Central = optCentral.value
    gModel.Multistart = chkMultistart.value
    gModel.MutationRate = mut
    gModel.PopSize = CLng(pop)
    gModel.Seed = CLng(sd)
    gModel.MaxNoImprove = CLng(mni)
    gModel.RequireBounds = chkBounds.value
    SaveFields = True
End Function

Public Sub OnFlatButton(ByVal key As String)
    Select Case key
        Case "tab0", "tab1", "tab2"
            ShowTab CLng(Right$(key, 1))
        Case "ok"
            If SaveFields() Then Me.Hide
        Case "cancel"
            Me.Hide
    End Select
End Sub

Private Sub cmdEscape_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub fraAll_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub fraSmooth_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub fraEvo_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub
