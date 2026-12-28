VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSolverResult
   Caption         =   "LAMBDA Solver Results"
   ClientHeight    =   3200
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmSolverResult"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  LAMBDA Solver: the outcome of a solve (modSolverUI.gResult). The variable
'  cells already show the solution; the user keeps it or restores the values
'  they started from, and may ask for a live formula as well. Sets
'  modSolverUI.gKeep, gLive and gReturn.
' ----------------------------------------------------------------------------
Private lblHead As MSForms.label
Private lblMessage As MSForms.label
Private lblDetail As MSForms.label
Private optKeep As MSForms.OptionButton
Private optRestore As MSForms.OptionButton
Private chkReturn As MSForms.CheckBox
Private chkLive As MSForms.CheckBox
Private WithEvents cmdEscape As MSForms.CommandButton
Private mButtons As Collection

Private Sub UserForm_Initialize()
    Me.width = 404
    Me.Height = 268
    modModernUI.StyleForm Me
    Set mButtons = New Collection

    Set lblHead = modModernUI.AddLabel(Me, "lblHead", "", 16, 14, 370, 20, False, True, 11)
    Set lblMessage = modModernUI.AddLabel(Me, "lblMessage", "", 16, 38, 370, 32)
    Set lblDetail = modModernUI.AddLabel(Me, "lblDetail", "", 16, 72, 370, 28, True)
    Set optKeep = modModernUI.AddOption(Me, "optKeep", "Keep Solution", 16, 108, 200, "result")
    Set optRestore = modModernUI.AddOption(Me, "optRestore", "Restore Original Values", 16, 128, 200, "result")
    Set chkLive = modModernUI.AddCheck(Me, "chkLive", "Also insert a live formula that re-solves when the data changes", 16, 156, 370)
    Set chkReturn = modModernUI.AddCheck(Me, "chkReturn", "Return to the LAMBDA Solver dialog", 16, 176, 260)

    mButtons.Add modModernUI.AddFlatButton(Me, Me, "ok", "OK", 224, 206, 76, 24, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "cancel", "Cancel", 308, 206, 76, 24)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
End Sub

Public Sub LoadResult(ByVal methodName As String)
    Dim r As TSolverResult, d As String
    r = modSolverUI.gResult
    Select Case r.Status
        Case 0, 14: lblHead.caption = "Solution found"
        Case 3, 15, 16: lblHead.caption = "Stopped before the end"
        Case Else: lblHead.caption = "No solution"
    End Select
    lblMessage.caption = r.Message
    d = methodName & "  |  " & Format$(r.Seconds, "0.0") & " s"
    If r.HasX Then
        d = "Objective " & Format$(r.Objective, "#,##0.######") & "  |  " & d & _
            "  |  " & r.Iterations & IIf(r.Iterations = 1, " iteration", " iterations")
    End If
    lblDetail.caption = d
    optKeep.Enabled = r.HasX
    If r.HasX Then optKeep.value = True Else optRestore.value = True
End Sub

Private Sub Finish(ByVal ok As Boolean)
    modSolverUI.gKeep = ok And optKeep.value
    modSolverUI.gReturn = ok And chkReturn.value
    modSolverUI.gLive = ok And chkLive.value
    Me.Hide
End Sub

Public Sub OnFlatButton(ByVal key As String)
    Finish key = "ok"
End Sub

Private Sub cmdEscape_Click()
    Finish False
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Finish False
    End If
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub
