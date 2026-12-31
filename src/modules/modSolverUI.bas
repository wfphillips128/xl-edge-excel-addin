Attribute VB_Name = "modSolverUI"
' =============================================================================
' modSolverUI - the LAMBDA Solver dialog: the ribbon's entry point and the
' loop that runs the forms.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' HOW THE RANGE PICKERS WORK. A modal form cannot let the user click on the
' sheet, and XL Edge uses no RefEdit control and no Windows API calls. So a form
' that needs a range sets gAction = "pick", says which box it is for, and hides.
' The loop below asks for the range with Application.InputBox(Type:=8), hands
' it to the form, and shows the form again. Constraints, Options and Solve work
' the same way: the form records what the user asked for, and this module does
' it. The forms keep their state between showings because they are hidden, not
' unloaded.
'
' THE MODEL. gModel is the model being edited; the forms read and write it.
' It is saved into the sheet's hidden solver_* names on Solve and on Close, as
' Excel's Solver does, so either tool can open it next time.
' =============================================================================
Option Explicit
Option Private Module

Public Const SOLVER_TITLE As String = "LAMBDA Solver"

Public gModel As TSolverModel       ' the model being edited
Public gSheet As Worksheet          ' the sheet it belongs to
Public gResult As TSolverResult     ' the last solve, for the result form

' What the form that just hid asked for: "pick", "addcon", "changecon",
' "options", "solve", "close"; "ok", "add" from the constraint form; "" = cancel.
Public gAction As String
Public gPickWhat As String          ' the box a pick fills
Public gPickPrompt As String
Public gPickDefault As String

' The constraint being added or changed (gConIndex = 0 when adding).
Public gConIndex As Long
Public gConLhs As String
Public gConRel As Long
Public gConRhs As String

' The result form's choices.
Public gKeep As Boolean
Public gReturn As Boolean
Public gLive As Boolean


' The ribbon button: XL Edge > Stat Tools > LAMBDA Solver...
Public Sub UI_ShowLambdaSolver()
    Dim why As String, f As frmLambdaSolver, picked As String

    If ActiveWorkbook Is Nothing Then
        MsgBox "Open a workbook first.", vbInformation, SOLVER_TITLE
        Exit Sub
    End If
    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "Select a worksheet first: the model lives on a worksheet.", vbInformation, SOLVER_TITLE
        Exit Sub
    End If
    If Not modSolverLib.SolverBundleReady(why) Then
        MsgBox why, vbExclamation, SOLVER_TITLE
        Exit Sub
    End If

    On Error GoTo Failed
    Set gSheet = ActiveSheet
    If Not modSolverModel.ReadModel(gSheet, gModel) Then
        ' A new model starts from the active cell, as Excel's Solver does.
        If TypeName(Selection) = "Range" Then
            If ActiveCell.HasFormula Then gModel.Objective = ActiveCell.Address
        End If
    End If

    Set f = New frmLambdaSolver
    f.LoadModel
    modModernUI.CenterOnExcel f
    Do
        gAction = ""
        f.Show
        Select Case gAction
            Case "pick"
                picked = PickRange(gPickPrompt, gPickDefault)
                If Len(picked) > 0 Then f.SetPicked gPickWhat, picked
            Case "addcon", "changecon"
                EditConstraint gAction = "changecon"
                f.RefreshConstraints
            Case "options"
                ShowOptions
            Case "solve"
                If RunSolve() Then Exit Do
            Case Else                                ' Close, Esc or the X
                modSolverModel.WriteModel gSheet, gModel
                Exit Do
        End Select
    Loop
    Unload f
    Set gSheet = Nothing
    Exit Sub

Failed:
    MsgBox "The LAMBDA Solver stopped: " & Err.description, vbExclamation, SOLVER_TITLE
    On Error Resume Next
    modSolverEngine.RestoreOriginal
    If Not f Is Nothing Then Unload f
    Set gSheet = Nothing
End Sub

' A range from the user, as the dialog shows it, or "" if they cancelled.
Private Function PickRange(ByVal prompt As String, ByVal dflt As String) As String
    Dim r As Range
    On Error Resume Next
    If Not ActiveSheet Is gSheet Then gSheet.Activate
    Set r = Application.InputBox(prompt, SOLVER_TITLE, dflt, Type:=8)
    On Error GoTo 0
    If r Is Nothing Then Exit Function
    PickRange = modSolverModel.RangeText(r, gSheet)
End Function

Private Sub EditConstraint(ByVal changing As Boolean)
    Dim cf As frmSolverConstraint, picked As String

    If changing Then
        gConLhs = gModel.Cons(gConIndex).lhs
        gConRel = gModel.Cons(gConIndex).rel
        gConRhs = gModel.Cons(gConIndex).rhs
    Else
        gConIndex = 0
        gConLhs = ""
        gConRel = REL_LE
        gConRhs = ""
    End If

    Set cf = New frmSolverConstraint
    cf.LoadFields changing
    modModernUI.CenterOnExcel cf
    Do
        gAction = ""
        cf.Show
        Select Case gAction
            Case "pick"
                picked = PickRange(gPickPrompt, gPickDefault)
                If Len(picked) > 0 Then cf.SetPicked gPickWhat, picked
            Case "ok"
                ApplyConstraint
                Exit Do
            Case "add"                               ' save this one, start the next
                ApplyConstraint
                gConIndex = 0
                cf.ClearForNext
            Case Else
                Exit Do
        End Select
    Loop
    Unload cf
End Sub

Private Sub ApplyConstraint()
    If gConIndex > 0 Then
        gModel.Cons(gConIndex).lhs = gConLhs
        gModel.Cons(gConIndex).rel = gConRel
        gModel.Cons(gConIndex).rhs = gConRhs
    Else
        modSolverModel.AddConstraint gModel, gConLhs, gConRel, gConRhs
    End If
End Sub

Private Sub ShowOptions()
    Dim o As frmSolverOptions
    Set o = New frmSolverOptions
    o.LoadFields
    modModernUI.CenterOnExcel o
    o.Show
    Unload o
End Sub

' Solve, show the result, keep or restore. True when the dialog should close.
Private Function RunSolve() As Boolean
    Dim msg As String, r As frmSolverResult, blank As TSolverResult

    msg = modSolverModel.ModelProblem(gSheet, gModel)
    If Len(msg) > 0 Then
        MsgBox msg, vbExclamation, SOLVER_TITLE
        Exit Function
    End If
    modSolverModel.WriteModel gSheet, gModel            ' saved when solved, as Solver does

    gResult = blank
    If Not modSolverEngine.SolveModel(gSheet, gModel, gResult) Then
        MsgBox gResult.Message, vbInformation, SOLVER_TITLE
        Exit Function
    End If

    gKeep = False
    gReturn = False
    gLive = False
    Set r = New frmSolverResult
    r.LoadResult modSolverEngine.MethodLabel(gModel.Method)
    modModernUI.CenterOnExcel r
    r.Show
    Unload r
    If gKeep And gResult.HasX Then
        modSolverEngine.KeepSolution
    Else
        modSolverEngine.RestoreOriginal
    End If
    If gLive Then InsertLive
    RunSolve = Not gReturn
End Function

' Ask for a cell and write the model's solve there as a live formula.
Private Sub InsertLive()
    Dim picked As String, target As Range, why As String, added As Long, n As Long, area As Range

    picked = PickRange("Select the cell for the live formula. It spills a summary 2 columns wide: " & _
                       "Status, Message, Objective, Iterations and one row per variable.", "")
    If Len(picked) = 0 Then Exit Sub
    Set target = modSolverModel.RefRange(gSheet, picked)
    If target Is Nothing Then Exit Sub
    Set target = target.Cells(1, 1)
    n = modSolverModel.RefRange(gSheet, gModel.Changing).CountLarge
    Set area = target.Resize(4 + n, 2)
    If Application.WorksheetFunction.CountA(area) > 0 Then
        If MsgBox("The cells " & area.Address(False, False) & " are not empty. The formula needs them " & _
                  "to spill into. Put it there anyway (their contents will be replaced)?", _
                  vbOKCancel + vbExclamation, SOLVER_TITLE) <> vbOK Then Exit Sub
        area.ClearContents
    End If
    If modSolverEngine.InsertLiveFormula(gSheet, gModel, target, why, added) Then
        MsgBox "The live formula is in " & target.Address(False, False) & " on " & target.Worksheet.name & _
               ". It re-solves whenever the model's inputs change, and keeps working without XL Edge" & _
               IIf(added > 0, " (" & added & " Solver LAMBDA functions were added to the workbook).", "."), _
               vbInformation, SOLVER_TITLE
    Else
        MsgBox why, vbExclamation, SOLVER_TITLE
    End If
End Sub

'#TEST-HOOKS-BEGIN  (removed from release builds by toolsuild.py)
' Tests only: build every LAMBDA Solver form without showing it (a bad control
' property fails here, which compiling cannot catch), load the sheet's model
' into the main form and save it back. Returns "ok|<model as saved>" or the error.
Public Function TestHook_LoadForms(ByVal ws As Worksheet) As String
    Dim f As frmLambdaSolver, c As frmSolverConstraint, o As frmSolverOptions, r As frmSolverResult
    Dim blank As TSolverResult
    On Error GoTo Failed
    Set gSheet = ws
    If Not modSolverModel.ReadModel(ws, gModel) Then modSolverModel.DefaultModel gModel
    Set f = New frmLambdaSolver
    f.LoadModel
    f.OnFlatButton "options"                     ' saves the boxes back into gModel, then hides
    Unload f
    gConLhs = "$B$2": gConRel = REL_INT: gConRhs = ""
    Set c = New frmSolverConstraint
    c.LoadFields True
    c.ClearForNext
    Unload c
    Set o = New frmSolverOptions
    o.LoadFields
    o.OnFlatButton "tab2"
    o.OnFlatButton "ok"                          ' every box valid: saves and hides
    Unload o
    gResult = blank
    gResult.Message = "test"
    Set r = New frmSolverResult
    r.LoadResult "Simplex LP"
    Unload r
    TestHook_LoadForms = "ok|" & gModel.Objective & "|" & gModel.Goal & "|" & gModel.Changing & "|" & _
                         gModel.NCon & "|" & gModel.Method & "|" & gModel.NonNeg & "|" & gModel.MaxSub
    Set gSheet = Nothing
    Exit Function
Failed:
    TestHook_LoadForms = "Error " & Err.Number & ": " & Err.description
    Set gSheet = Nothing
End Function
'#TEST-HOOKS-END
