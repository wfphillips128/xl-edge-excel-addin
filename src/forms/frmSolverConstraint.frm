VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSolverConstraint
   Caption         =   "Add Constraint"
   ClientHeight    =   1600
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6900
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmSolverConstraint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  LAMBDA Solver: add or change one constraint. Works on modSolverUI.gConLhs /
'  gConRel / gConRhs and hides with gAction "ok", "add" (keep it and start the
'  next), "pick" (a range from the sheet), or "" (cancel).
' ----------------------------------------------------------------------------
Private txtLhs As MSForms.TextBox
Private WithEvents cboRel As MSForms.ComboBox
Private txtRhs As MSForms.TextBox
Private WithEvents cmdEscape As MSForms.CommandButton
Private mButtons As Collection
Private mPickRhs As clsFlatButton

Private Sub UserForm_Initialize()
    Dim pick As String
    Me.width = 474
    Me.Height = 142
    modModernUI.StyleForm Me
    Set mButtons = New Collection
    pick = ChrW$(&H2191)

    modModernUI.AddLabel Me, "lblLhs", "Cell Reference:", 16, 14, 150, 16
    Set txtLhs = modModernUI.AddText(Me, "txtLhs", 16, 32, 150)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "picklhs", pick, 170, 32, 26, 20)

    Set cboRel = modModernUI.AddCombo(Me, "cboRel", 206, 32, 58, Array("<=", "=", ">=", "int", "bin"))

    modModernUI.AddLabel Me, "lblRhs", "Constraint:", 274, 14, 150, 16
    Set txtRhs = modModernUI.AddText(Me, "txtRhs", 274, 32, 150)
    Set mPickRhs = modModernUI.AddFlatButton(Me, Me, "pickrhs", pick, 428, 32, 26, 20)
    mButtons.Add mPickRhs

    mButtons.Add modModernUI.AddFlatButton(Me, Me, "ok", "OK", 214, 72, 76, 24, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "add", "Add", 296, 72, 76, 24)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "cancel", "Cancel", 378, 72, 76, 24)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
End Sub

Public Sub LoadFields(ByVal changing As Boolean)
    Me.caption = IIf(changing, "Change Constraint", "Add Constraint")
    txtLhs.Text = modSolverUI.gConLhs
    cboRel.ListIndex = modSolverUI.gConRel - 1
    If modSolverUI.gConRel <= REL_GE Then txtRhs.Text = modSolverUI.gConRhs
    RelChanged
End Sub

' After Add: an empty form for the next constraint.
Public Sub ClearForNext()
    Me.caption = "Add Constraint"
    txtLhs.Text = ""
    txtRhs.Text = ""
    cboRel.ListIndex = 0
    RelChanged
End Sub

Public Sub SetPicked(ByVal what As String, ByVal ref As String)
    Select Case what
        Case "lhs": txtLhs.Text = ref
        Case "rhs": txtRhs.Text = ref
    End Select
End Sub

' An integer or binary constraint has no right side to type.
Private Sub RelChanged()
    Dim fixedRhs As Boolean
    fixedRhs = (cboRel.ListIndex >= 3)
    If fixedRhs Then
        txtRhs.Text = IIf(cboRel.ListIndex = 3, "integer", "binary")
    ElseIf txtRhs.Text = "integer" Or txtRhs.Text = "binary" Then
        txtRhs.Text = ""
    End If
    txtRhs.Enabled = Not fixedRhs
    txtRhs.BackColor = IIf(fixedRhs, modModernUI.UI_PANEL, modModernUI.UI_BACK)
    mPickRhs.Enabled = Not fixedRhs
End Sub

' "" when the boxes make a constraint, otherwise what is wrong.
Private Function Problem() As String
    Dim v As Double, rhs As String, l As Range, r As Range
    Set l = modSolverModel.RefRange(modSolverUI.gSheet, txtLhs.Text)
    If l Is Nothing Then
        Problem = "Cell Reference must be a cell or range on the sheet, such as $B$5 or $B$5:$B$9."
        Exit Function
    End If
    If cboRel.ListIndex >= 3 Then Exit Function
    rhs = Trim$(txtRhs.Text)
    If Len(rhs) = 0 Then
        Problem = "Type the constraint's right side: a number, a cell reference or a formula (=...)."
        Exit Function
    End If
    If Left$(rhs, 1) = "=" Or modModernUI.ReadNumber(rhs, v) Then Exit Function
    Set r = modSolverModel.RefRange(modSolverUI.gSheet, rhs)
    If r Is Nothing Then
        Problem = "'" & rhs & "' is not a number, a cell reference or a formula (=...)."
    ElseIf r.CountLarge <> 1 And r.CountLarge <> l.CountLarge Then
        Problem = "The right side must be one cell, or the same number of cells as the Cell Reference."
    End If
End Function

Private Sub Leave(ByVal action As String)
    modSolverUI.gAction = action
    Me.Hide
End Sub

Public Sub OnFlatButton(ByVal key As String)
    Dim msg As String
    Select Case key
        Case "picklhs", "pickrhs"
            modSolverUI.gPickWhat = IIf(key = "picklhs", "lhs", "rhs")
            modSolverUI.gPickPrompt = IIf(key = "picklhs", "Select the cells the constraint applies to.", _
                                          "Select the cell(s) holding the right side.")
            modSolverUI.gPickDefault = IIf(key = "picklhs", txtLhs.Text, txtRhs.Text)
            Leave "pick"
        Case "ok", "add"
            msg = Problem()
            If Len(msg) > 0 Then
                MsgBox msg, vbExclamation, modSolverUI.SOLVER_TITLE
                Exit Sub
            End If
            modSolverUI.gConLhs = Trim$(txtLhs.Text)
            modSolverUI.gConRel = cboRel.ListIndex + 1
            modSolverUI.gConRhs = Trim$(txtRhs.Text)
            Leave key
        Case "cancel"
            Leave ""
    End Select
End Sub

Private Sub cboRel_Change()
    RelChanged
End Sub

Private Sub cmdEscape_Click()
    Leave ""
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Leave ""
    End If
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub
