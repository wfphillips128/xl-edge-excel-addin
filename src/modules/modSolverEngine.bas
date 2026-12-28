Attribute VB_Name = "modSolverEngine"
' =============================================================================
' modSolverEngine - solves a worksheet's Solver model with the Solver LAMBDA
' library. No user interface.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' SIMPLEX LP ON A CELL MODEL, STEP BY STEP
'   1. Read the coefficients from the sheet itself. Each variable cell is
'      nudged by one step in turn, the sheet recalculates, and the change in the
'      objective and in each constraint's (left side - right side) is that
'      variable's coefficient. A linear model gives exact coefficients this way.
'   2. Check the model really is linear: move every variable at once to a test
'      point and compare the sheet with what the coefficients predict. If they
'      disagree the result is status 7, as Excel's Solver reports it.
'   3. Put the coefficients on this add-in's hidden sheet, define the LAMBDA
'      functions the solve needs in the add-in for the moment, and calculate one
'      fx.SolveLP<lambda> formula over those ranges. Then clear the sheet and
'      remove the functions again.
' WHY ON THE ADD-IN'S SHEET. A real model's coefficients do not fit inside one
' formula (Excel allows 8,192 characters; one 20-variable model needs ~32,000).
' Ranges have no such limit. And the user's workbook is not touched: it changes
' only when they choose Keep Solution (and when the model itself is saved).
'
' The variable cells show the solution while the result dialog is open, as in
' Excel's Solver. KeepSolution / RestoreOriginal end that state.
'
' SMOOTH NONLINEAR, EVOLUTIONARY, NELDER-MEAD. modSolverCompile turns the model
' into LAMBDA(x_, ...) functions and one call such as
'   fx.SolveNonlinear<lambda>(LAMBDA(x_, ...), {1;2}, "max", LAMBDA(x_, ...), ...)
' That formula refers to the user's cells and may call the user's own named
' functions, so it is evaluated in the user's workbook: the library functions
' are defined there for the moment, the call is stored in a hidden name as a
' zero-argument LAMBDA (a long formula that is not a LAMBDA is refused by
' Excel when the name is created), evaluated once, and everything is removed.
' InsertLiveFormula writes the same call into a cell instead, to stay.
' =============================================================================
Option Explicit
Option Private Module

Public Type TSolverResult
    Status As Long
    Message As String
    Objective As Double
    HasX As Boolean          ' X holds a solution (solved, or a usable stop)
    Iterations As Long
    NVar As Long
    X() As Double            ' 1 To NVar
    Seconds As Double
End Type

Private Const LIN_TOL As Double = 0.000001   ' relative error that still counts as linear
Private Const FREE_LOWER As Double = -1E+30  ' "no lower bound" to the LAMBDA library
Private Const SCRATCH_COL As Long = 8        ' column H: A:F of the sheet hold the bundle
Private Const EVAL_NAME As String = "xle_solver_eval"
Private Const MAX_FORMULA As Long = 8192

' The cells being solved, and what they held before, until Keep or Restore.
Private mCells As Collection
Private mOrig() As Variant

' Constraint rows, one per left-hand cell.
Private mLhs() As Range
Private mRhsCell() As Range                  ' Nothing when the right side is not a cell
Private mRhsConst() As Double
Private mRhsFormula() As String              ' "" unless the right side is a formula
Private mRel() As Long
Private mRows As Long


' --- the public entry points ---------------------------------------------------

' Solve the model. True when a solve ran: res says how it went, and the variable
' cells show the solution if res.HasX. False when the model cannot be solved
' as it stands: res.Message says why, and nothing was changed.
Public Function SolveModel(ByVal ws As Worksheet, ByRef m As TSolverModel, ByRef res As TSolverResult) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim blank As TSolverResult
    res = blank
    EndPending                                 ' a solve left open would be kept

    res.Message = modSolverModel.ModelProblem(ws, m)
    If Len(res.Message) > 0 Then Exit Function
    If Not modSolverLib.SolverBundleReady(res.Message) Then Exit Function

    Select Case m.Method
        Case METHOD_LP
            SolveModel = SolveLP(ws, m, res)
        Case Else
            SolveModel = SolveCompiled(ws, m, res)
    End Select
End Function

' The user chose Keep Solution: the cells keep the values they show.
Public Sub KeepSolution()
    Set mCells = Nothing
    Erase mOrig
End Sub

' The user chose Restore Original Values.
Public Sub RestoreOriginal()
    Dim i As Long
    If mCells Is Nothing Then Exit Sub
    For i = 1 To mCells.count
        mCells(i).Formula = mOrig(i)
    Next i
    Set mCells = Nothing
    Erase mOrig
End Sub

' For tests and automation: solve the sheet's saved model, keep or restore,
' and return Array(status, message, objective, iterations, x1 ... xn), or the
' reason text when it could not be solved.
Public Function SolveSheetModel(ByVal ws As Worksheet, ByVal keep As Boolean) As Variant
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim m As TSolverModel, r As TSolverResult, out() As Variant, j As Long
    On Error GoTo Failed
    If Not modSolverModel.ReadModel(ws, m) Then
        SolveSheetModel = "The sheet has no Solver model."
        Exit Function
    End If
    If Not SolveModel(ws, m, r) Then
        SolveSheetModel = r.Message
        Exit Function
    End If
    If keep And r.HasX Then KeepSolution Else RestoreOriginal
    ReDim out(0 To 3 + IIf(r.HasX, r.NVar, 0))     ' no x when there is no solution
    out(0) = r.Status
    out(1) = r.Message
    out(2) = r.Objective
    out(3) = r.Iterations
    If r.HasX Then
        For j = 1 To r.NVar
            out(3 + j) = r.X(j)
        Next j
    End If
    SolveSheetModel = out
    Exit Function
Failed:
    SolveSheetModel = "Error: " & Err.description
    On Error Resume Next
    RestoreOriginal
End Function

Public Function MethodLabel(ByVal meth As String) As String
    Select Case meth
        Case METHOD_LP: MethodLabel = "Simplex LP"
        Case METHOD_EVOLUTIONARY: MethodLabel = "Evolutionary"
        Case METHOD_NELDERMEAD: MethodLabel = "Nelder-Mead"
        Case Else: MethodLabel = "Smooth Nonlinear"
    End Select
End Function

' Plain-English text for the codes this module sets itself. The codes and
' wording of a finished solve come from the library (fx.SolveStatus<lambda>).
Private Function OwnMessage(ByVal code As Long) As String
    Select Case code
        Case 7: OwnMessage = "The model is not linear, so Simplex LP cannot solve it. " & _
                             "Check the formulas, or choose another method."
        Case 9: OwnMessage = "The objective or a constraint cell returned an error value, or text."
        Case Else: OwnMessage = "The solve did not finish."
    End Select
End Function

' A solve left open (the dialog was closed without choosing) keeps its values.
Private Sub EndPending()
    If Not mCells Is Nothing Then KeepSolution
End Sub


' --- Smooth Nonlinear, Evolutionary, Nelder-Mead: compiled ---------------------

Private Function SolveCompiled(ByVal ws As Worksheet, ByRef m As TSolverModel, ByRef res As TSolverResult) As Boolean
    Dim c As TCompiled, why As String, f As String, fn As String, added As Collection, v As Variant
    Dim vcells As New Collection, cell As Range, j As Long, n As Long, t0 As Double, wb As Workbook

    t0 = Timer
    For Each cell In modSolverModel.RefRange(ws, m.Changing).Cells
        vcells.Add cell
    Next cell
    n = vcells.count
    If Not modSolverCompile.CompileModel(ws, m, False, c, why) Then
        res.Message = why
        Exit Function
    End If
    fn = modSolverCompile.MethodFunction(m.Method)
    f = modSolverCompile.BuildCall(fn, m, c, "TRUE")
    If modSolverCompile.StoredLength(f, c) > MAX_FORMULA Then
        res.Message = TooLong(modSolverCompile.StoredLength(f, c))
        Exit Function
    End If

    Set wb = ws.Parent
    ReDim mOrig(1 To n)
    For j = 1 To n
        mOrig(j) = vcells(j).Formula
    Next j

    AppStateManager.FastModeOn
    On Error GoTo Failed
    Set added = modSolverLib.InstallTemporary(wb, Array(fn, "fx.SolveOptions"), why)
    If added Is Nothing Then
        res.Message = why
        AppStateManager.FastModeOff
        Exit Function
    End If
    DropEvalName wb
    wb.names.Add name:=EVAL_NAME, RefersTo:="=LAMBDA(" & f & ")", Visible:=False
    v = ws.Evaluate(EVAL_NAME & "()")
    DropEvalName wb
    modSolverLib.RemoveTemporary wb, added
    Set added = Nothing
    AppStateManager.FastModeOff
    On Error GoTo 0

    If Not ReadSummary(v, n, res) Then Exit Function
    res.Seconds = Timer - t0
    res.NVar = n
    If res.HasX Then
        For j = 1 To n
            vcells(j).Value2 = res.X(j)
        Next j
        Application.Calculate
    End If
    Set mCells = vcells
    SolveCompiled = True
    Exit Function

Failed:
    why = Err.description
    On Error Resume Next
    DropEvalName wb
    modSolverLib.RemoveTemporary wb, added
    AppStateManager.FastModeOff
    On Error GoTo 0
    res.Message = "Excel could not evaluate the compiled model: " & why
End Function

Private Sub DropEvalName(ByVal wb As Workbook)
    On Error Resume Next
    wb.names(EVAL_NAME).Delete
    On Error GoTo 0
End Sub

Private Function TooLong(ByVal stored As Long) As String
    TooLong = "The compiled model is about " & Format$(stored, "#,##0") & " characters, and Excel's " & _
              "limit for one formula is " & Format$(MAX_FORMULA, "#,##0") & ". Fewer cells between the " & _
              "variables and the objective (or constraints) make it shorter; Simplex LP has no such " & _
              "limit for linear models."
End Function

' The summary every solver returns with Info = TRUE: Status, Message, Objective,
' Iterations, x1 ... xn, found by label. False (with res.Message) if v is not one.
Private Function ReadSummary(ByVal v As Variant, ByVal n As Long, ByRef res As TSolverResult) As Boolean
    Dim i As Long, lbl As String, k As Long, found As Long
    If Not IsArray(v) Then
        res.Message = "The solve returned " & ErrText(v) & " instead of a result."
        Exit Function
    End If
    ReDim res.X(1 To n)
    For i = LBound(v, 1) To UBound(v, 1)
        lbl = CStr(v(i, LBound(v, 2)))
        Select Case lbl
            Case "Status": res.Status = CLng(NumOr0(v(i, LBound(v, 2) + 1))): found = found + 1
            Case "Message": res.Message = CStr(v(i, LBound(v, 2) + 1))
            Case "Objective": res.Objective = NumOr0(v(i, LBound(v, 2) + 1))
            Case "Iterations": res.Iterations = CLng(NumOr0(v(i, LBound(v, 2) + 1)))
            Case Else
                If lbl Like "x#*" Then
                    k = CLng(Mid$(lbl, 2))
                    If k >= 1 And k <= n Then res.X(k) = NumOr0(v(i, LBound(v, 2) + 1))
                End If
        End Select
    Next i
    If found = 0 Then
        res.Message = "The solve returned an unexpected result."
        Exit Function
    End If
    Select Case res.Status
        Case 0, 1, 2, 3, 14, 15, 16, 17: res.HasX = True
    End Select
    ReadSummary = True
End Function

Private Function ErrText(ByVal v As Variant) As String
    If IsError(v) Then
        Select Case Val(Mid$(CStr(v), 7))         ' CStr gives "Error 2015"
            Case 2007: ErrText = "#DIV/0!"
            Case 2015: ErrText = "#VALUE!"
            Case 2023: ErrText = "#REF!"
            Case 2029: ErrText = "#NAME?"
            Case 2036: ErrText = "#NUM!"
            Case 2042: ErrText = "#N/A"
            Case 2045: ErrText = "#SPILL!"
            Case 2047: ErrText = "#BLOCKED!"
            Case 2049: ErrText = "#FIELD!"
            Case 2050: ErrText = "#CALC!"
            Case Else: ErrText = "an error value"
        End Select
    Else
        ErrText = "'" & CStr(v) & "'"
    End If
End Function

' Write the model's solve into target as a live formula: it recalculates with the
' model's inputs, and spills the summary (Status, Message, Objective, Iterations,
' x1 ...). The library functions it calls are installed into the workbook to
' stay. added: how many were added. False with why if it could not be done.
Public Function InsertLiveFormula(ByVal ws As Worksheet, ByRef m As TSolverModel, ByVal target As Range, _
                                  ByRef why As String, ByRef added As Long) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim c As TCompiled, f As String, fn As String, fromVersion As String

    why = modSolverModel.ModelProblem(ws, m)
    If Len(why) > 0 Then Exit Function
    If target.Worksheet.Parent.name <> ws.Parent.name Then
        why = "The live formula must go in the same workbook as the model."
        Exit Function
    End If
    If Not modSolverCompile.CompileModel(ws, m, True, c, why) Then Exit Function
    fn = modSolverCompile.MethodFunction(m.Method)
    f = modSolverCompile.BuildCall(fn, m, c, "TRUE")
    If modSolverCompile.StoredLength(f, c) > MAX_FORMULA Then
        why = TooLong(modSolverCompile.StoredLength(f, c))
        Exit Function
    End If
    If Not modSolverLib.SolverEnsureFunctions(ws.Parent, Array(fn, "fx.SolveOptions"), added, fromVersion, why) Then
        Exit Function
    End If
    On Error Resume Next
    target.Cells(1, 1).Formula2 = "=" & f
    If Err.Number <> 0 Then why = "Excel refused the formula: " & Err.description
    On Error GoTo 0
    InsertLiveFormula = (Len(why) = 0)
End Function

'#TEST-HOOKS-BEGIN  (removed from release builds by tools\build.py)
' Tests only: the compiled call for the sheet's model ("refused: ..." if not).
Public Function TestHook_Compile(ByVal ws As Worksheet) As String
    Dim m As TSolverModel, c As TCompiled, why As String
    If Not modSolverModel.ReadModel(ws, m) Then Exit Function
    If modSolverCompile.CompileModel(ws, m, False, c, why) Then
        TestHook_Compile = "=" & modSolverCompile.BuildCall(modSolverCompile.MethodFunction(m.Method), m, c, "TRUE")
    Else
        TestHook_Compile = "refused: " & why
    End If
End Function

' Tests only: InsertLiveFormula for the sheet's saved model. "ok" or the reason.
Public Function TestHook_InsertLive(ByVal ws As Worksheet, ByVal target As Range) As String
    Dim m As TSolverModel, why As String, added As Long
    If Not modSolverModel.ReadModel(ws, m) Then Exit Function
    If InsertLiveFormula(ws, m, target, why, added) Then TestHook_InsertLive = "ok" Else TestHook_InsertLive = why
End Function
'#TEST-HOOKS-END


' --- Simplex LP ---------------------------------------------------------------

Private Function SolveLP(ByVal ws As Worksheet, ByRef m As TSolverModel, ByRef res As TSolverResult) As Boolean
    Dim vcells As New Collection, c As Range, n As Long, j As Long, i As Long
    Dim objCell As Range, varIndex As Object
    Dim x0() As Double, h() As Double, cv() As Double, A() As Double, b() As Double
    Dim f0 As Double, g0() As Double, fj As Double, gj() As Double
    Dim xr() As Double, fr As Double, gr() As Double, linErr As Double, pred As Double
    Dim konst As Double, rs As Double, t0 As Double
    Dim isInt() As Boolean, isBin() As Boolean, hasLower() As Boolean
    Dim added As Collection, why As String, sh As Worksheet, used As Range
    Dim cellsMoved As Boolean

    t0 = Timer
    For Each c In modSolverModel.RefRange(ws, m.Changing).Cells
        vcells.Add c
    Next c
    n = vcells.count
    If n > 2000 Then
        res.Message = "The model has " & n & " variable vcells. The LAMBDA Solver handles up to 2,000."
        Exit Function
    End If
    Set varIndex = CreateObject("Scripting.Dictionary")
    For j = 1 To n
        varIndex(vcells(j).Address) = j
    Next j
    If Len(m.Objective) > 0 Then Set objCell = modSolverModel.RefRange(ws, m.Objective)

    ' integer / binary types, explicit lower bounds, constraint rows
    ReDim isInt(1 To n): ReDim isBin(1 To n): ReDim hasLower(1 To n)
    res.Message = BuildRows(ws, m, varIndex, isInt, isBin, hasLower)
    If Len(res.Message) > 0 Then Exit Function

    ReDim mOrig(1 To n)
    ReDim x0(1 To n): ReDim h(1 To n): ReDim cv(1 To n)
    ReDim A(1 To IIf(mRows > 0, mRows, 1), 1 To n)
    ReDim b(1 To IIf(mRows > 0, mRows, 1))
    For j = 1 To n
        mOrig(j) = vcells(j).Formula
        x0(j) = NumOr0(vcells(j).Value2)
        h(j) = IIf(Abs(x0(j)) > 1, Abs(x0(j)), 1)
    Next j

    AppStateManager.FastModeOn
    On Error GoTo Failed

    ' 1. coefficients, one variable at a time
    If Not EvalModel(objCell, f0, g0) Then GoTo ErrorValue
    For j = 1 To n
        cellsMoved = True
        vcells(j).Value2 = x0(j) + h(j)
        If Not EvalModel(objCell, fj, gj) Then GoTo ErrorValue
        cv(j) = (fj - f0) / h(j)
        For i = 1 To mRows
            A(i, j) = (gj(i) - g0(i)) / h(j)
        Next i
        vcells(j).Value2 = x0(j)
    Next j

    ' 2. linearity, at a fixed test point (the same every time: no randomness)
    ReDim xr(1 To n)
    rs = 12345
    For j = 1 To n
        rs = NextRand(rs)
        xr(j) = x0(j) + (rs / 2147483647# * 2 - 1) * h(j)
        vcells(j).Value2 = xr(j)
    Next j
    If Not EvalModel(objCell, fr, gr) Then GoTo ErrorValue
    pred = f0
    For j = 1 To n
        pred = pred + cv(j) * (xr(j) - x0(j))
    Next j
    linErr = Abs(fr - pred) / (1 + Abs(fr))
    For i = 1 To mRows
        pred = g0(i)
        For j = 1 To n
            pred = pred + A(i, j) * (xr(j) - x0(j))
        Next j
        If Abs(gr(i) - pred) / (1 + Abs(gr(i))) > linErr Then linErr = Abs(gr(i) - pred) / (1 + Abs(gr(i)))
    Next i
    PutBack vcells
    cellsMoved = False

    If linErr > LIN_TOL Then
        res.Status = 7
        res.Message = OwnMessage(7)
        GoTo Finish
    End If

    ' constraint rows as A x (rel) b, the objective as c x + konst
    For i = 1 To mRows
        b(i) = -g0(i)
        For j = 1 To n
            b(i) = b(i) + A(i, j) * x0(j)
        Next j
    Next i
    konst = f0
    For j = 1 To n
        konst = konst - cv(j) * x0(j)
    Next j

    ' 3. solve on the add-in's sheet
    Set added = modSolverLib.InstallTemporary(ThisWorkbook, Array("fx.SolveLP", "fx.SolveOptions"), why)
    If added Is Nothing Then
        res.Message = why
        AppStateManager.FastModeOff
        Exit Function
    End If
    Set sh = modSolverLib.SolverScratchSheet()
    Set used = RunLP(sh, m, n, cv, A, b, isInt, isBin, hasLower, konst, res)
    If Not used Is Nothing Then used.Clear
    modSolverLib.RemoveTemporary ThisWorkbook, added
    Set added = Nothing
    If Len(res.Message) > 0 And res.Status = -1 Then
        res.Status = 0
        AppStateManager.FastModeOff
        Exit Function
    End If

Finish:
    AppStateManager.FastModeOff
    res.Seconds = Timer - t0
    res.NVar = n
    If res.HasX Then
        For j = 1 To n
            vcells(j).Value2 = res.X(j)
        Next j
        Application.Calculate
    End If
    Set mCells = vcells                         ' Keep or Restore decides what stays
    SolveLP = True
    Exit Function

ErrorValue:
    PutBack vcells
    cellsMoved = False
    res.Status = 9
    res.Message = OwnMessage(9)
    GoTo Finish

Failed:
    why = Err.description
    On Error Resume Next
    If cellsMoved Then PutBack vcells
    If Not used Is Nothing Then used.Clear
    modSolverLib.RemoveTemporary ThisWorkbook, added
    AppStateManager.FastModeOff
    On Error GoTo 0
    res.Message = "The solve stopped: " & why
End Function

' Put the starting values back and recalculate.
Private Sub PutBack(ByVal vcells As Collection)
    Dim j As Long
    For j = 1 To vcells.count
        vcells(j).Formula = mOrig(j)
    Next j
    Application.Calculate
End Sub

' Park-Miller "minimal standard" step, exact in Double arithmetic.
Private Function NextRand(ByVal s As Double) As Double
    s = s * 16807#
    NextRand = s - Int(s / 2147483647#) * 2147483647#
End Function

Private Function NumOr0(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then Exit Function
    NumOr0 = CDbl(v)
End Function

' A cell's value as a number; False for an error value or text.
Private Function CellNum(ByVal v As Variant, ByRef d As Double) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then
        d = 0
    ElseIf VarType(v) = vbString Then
        Exit Function
    Else
        d = CDbl(v)
    End If
    CellNum = True
End Function

' Recalculate, then read the objective and every (left side - right side).
Private Function EvalModel(ByVal objCell As Range, ByRef f As Double, ByRef g() As Double) As Boolean
    Dim i As Long, l As Double, r As Double, v As Variant
    Application.Calculate
    f = 0
    If Not objCell Is Nothing Then
        If Not CellNum(objCell.Value2, f) Then Exit Function
    End If
    ReDim g(1 To IIf(mRows > 0, mRows, 1))
    For i = 1 To mRows
        If Not CellNum(mLhs(i).Value2, l) Then Exit Function
        If Not mRhsCell(i) Is Nothing Then
            If Not CellNum(mRhsCell(i).Value2, r) Then Exit Function
        ElseIf Len(mRhsFormula(i)) > 0 Then
            v = mLhs(i).Worksheet.Evaluate(mRhsFormula(i))
            If Not CellNum(v, r) Then Exit Function
        Else
            r = mRhsConst(i)
        End If
        g(i) = l - r
    Next i
    EvalModel = True
End Function

' Expand the constraints into one row per left-hand cell, and record integer
' and binary variables and which variables have an explicit lower bound. "" or
' what is wrong.
Private Function BuildRows(ByVal ws As Worksheet, ByRef m As TSolverModel, ByVal varIndex As Object, _
                           ByRef isInt() As Boolean, ByRef isBin() As Boolean, _
                           ByRef hasLower() As Boolean) As String
    Dim k As Long, lhs As Range, rhsR As Range, c As Range, i As Long, cnt As Long
    Dim rhsText As String, v As Double, rhsCells() As Range, isFormula As Boolean

    mRows = 0
    For k = 1 To m.NCon
        If m.Cons(k).rel <= REL_GE Then cnt = cnt + modSolverModel.RefRange(ws, m.Cons(k).lhs).CountLarge
    Next k
    If cnt > 5000 Then
        BuildRows = "The model has " & cnt & " constraint vcells. The LAMBDA Solver handles up to 5,000."
        Exit Function
    End If
    ReDim mLhs(1 To IIf(cnt > 0, cnt, 1))
    ReDim mRhsCell(1 To IIf(cnt > 0, cnt, 1))
    ReDim mRhsConst(1 To IIf(cnt > 0, cnt, 1))
    ReDim mRhsFormula(1 To IIf(cnt > 0, cnt, 1))
    ReDim mRel(1 To IIf(cnt > 0, cnt, 1))

    For k = 1 To m.NCon
        Set lhs = modSolverModel.RefRange(ws, m.Cons(k).lhs)
        Select Case m.Cons(k).rel
            Case REL_INT, REL_BIN
                For Each c In lhs.Cells
                    If c.Worksheet.name <> ws.name Or Not varIndex.Exists(c.Address) Then
                        BuildRows = "Constraint " & k & ": an integer or binary constraint must be on " & _
                                    "variable vcells, and " & c.Address(False, False) & " is not one."
                        Exit Function
                    End If
                    isInt(varIndex(c.Address)) = True
                    If m.Cons(k).rel = REL_BIN Then
                        isBin(varIndex(c.Address)) = True
                        hasLower(varIndex(c.Address)) = True
                    End If
                Next c
            Case REL_LE, REL_EQ, REL_GE
                rhsText = Trim$(m.Cons(k).rhs)
                isFormula = (Left$(rhsText, 1) = "=")
                Set rhsR = Nothing
                If Not isFormula And Not modModernUI.ReadNumber(rhsText, v) Then
                    Set rhsR = modSolverModel.RefRange(ws, rhsText)
                    If rhsR Is Nothing Then
                        BuildRows = "Constraint " & k & ": the right side '" & rhsText & _
                                    "' is not a number, a cell reference or a formula."
                        Exit Function
                    End If
                    If rhsR.CountLarge <> 1 And rhsR.CountLarge <> lhs.CountLarge Then
                        BuildRows = "Constraint " & k & ": the right side must be one cell, or the same " & _
                                    "number of vcells as the left side."
                        Exit Function
                    End If
                    ReDim rhsCells(1 To rhsR.CountLarge)
                    i = 0
                    For Each c In rhsR.Cells
                        i = i + 1
                        Set rhsCells(i) = c
                    Next c
                End If
                i = 0
                For Each c In lhs.Cells
                    i = i + 1
                    mRows = mRows + 1
                    Set mLhs(mRows) = c
                    mRel(mRows) = m.Cons(k).rel
                    If isFormula Then
                        mRhsFormula(mRows) = Mid$(rhsText, 2)
                    ElseIf rhsR Is Nothing Then
                        mRhsConst(mRows) = v
                    ElseIf rhsR.CountLarge = 1 Then
                        Set mRhsCell(mRows) = rhsCells(1)
                    Else
                        Set mRhsCell(mRows) = rhsCells(i)
                    End If
                    ' "x >= ..." or "x = ..." on a variable cell is an explicit lower
                    ' bound, so "non-negative" does not apply to that variable
                    If m.Cons(k).rel <> REL_LE And c.Worksheet.name = ws.name Then
                        If varIndex.Exists(c.Address) Then hasLower(varIndex(c.Address)) = True
                    End If
                Next c
        End Select
    Next k
End Function

' Write the linear model to the scratch area, calculate fx.SolveLP<lambda>, read
' the summary into res. Returns the range used, for the caller to clear. On a
' failure res.Status is -1 and res.Message says why.
Private Function RunLP(ByVal sh As Worksheet, ByRef m As TSolverModel, ByVal n As Long, _
                       ByRef cv() As Double, ByRef A() As Double, ByRef b() As Double, _
                       ByRef isInt() As Boolean, ByRef isBin() As Boolean, ByRef hasLower() As Boolean, _
                       ByVal konst As Double, ByRef res As TSolverResult) As Range
    Dim colA As Long, colRel As Long, colB As Long, colLo As Long, colTy As Long, colF As Long
    Dim cArr() As Variant, aArr() As Variant, relArr() As Variant, bArr() As Variant
    Dim loArr() As Variant, tyArr() As Variant, i As Long, j As Long, nRows As Long
    Dim f As String, cell As Range, v As Variant, goalText As String, opts As String
    Dim refC As String, refA As String, refRel As String, refB As String, refLo As String, refTy As String

    colA = SCRATCH_COL + 1
    colRel = colA + n
    colB = colRel + 1
    colLo = colB + 1
    colTy = colLo + 1
    colF = colTy + 1
    nRows = IIf(mRows > n, mRows, n)
    If nRows < 4 + n Then nRows = 4 + n                     ' room for the spilled summary
    Set RunLP = sh.Range(sh.Cells(1, SCRATCH_COL), sh.Cells(nRows, colF + 1))
    RunLP.Clear

    ReDim cArr(1 To n, 1 To 1): ReDim loArr(1 To n, 1 To 1): ReDim tyArr(1 To n, 1 To 1)
    For j = 1 To n
        cArr(j, 1) = cv(j)
        loArr(j, 1) = IIf(m.NonNeg And Not hasLower(j), 0, FREE_LOWER)
        tyArr(j, 1) = IIf(isBin(j), "bin", IIf(isInt(j), "int", ""))
    Next j
    sh.Cells(1, SCRATCH_COL).Resize(n, 1).Value2 = cArr
    sh.Cells(1, colLo).Resize(n, 1).Value2 = loArr
    sh.Cells(1, colTy).Resize(n, 1).Value2 = tyArr
    refC = sh.Cells(1, SCRATCH_COL).Resize(n, 1).Address
    refLo = sh.Cells(1, colLo).Resize(n, 1).Address
    refTy = sh.Cells(1, colTy).Resize(n, 1).Address

    If mRows > 0 Then
        ReDim aArr(1 To mRows, 1 To n): ReDim relArr(1 To mRows, 1 To 1): ReDim bArr(1 To mRows, 1 To 1)
        For i = 1 To mRows
            For j = 1 To n
                aArr(i, j) = A(i, j)
            Next j
            relArr(i, 1) = mRel(i)
            bArr(i, 1) = b(i)
        Next i
        sh.Cells(1, colA).Resize(mRows, n).Value2 = aArr
        sh.Cells(1, colRel).Resize(mRows, 1).Value2 = relArr
        sh.Cells(1, colB).Resize(mRows, 1).Value2 = bArr
        refA = sh.Cells(1, colA).Resize(mRows, n).Address
        refRel = sh.Cells(1, colRel).Resize(mRows, 1).Address
        refB = sh.Cells(1, colB).Resize(mRows, 1).Address
    End If

    Select Case m.Goal
        Case 2: goalText = """min"""
        Case 3: goalText = Num(m.ValueOf - konst)
        Case Else: goalText = """max"""
    End Select
    ' Precision, ..., Seed (7th), ..., IntegerOptimality (11th), IgnoreInteger,
    ' MaxSubproblems, MaxFeasible. Omitted arguments keep the library defaults.
    opts = modSolverLib.SolverName("fx.SolveOptions") & "(" & Num(m.Precision) & ",,,,,," & m.Seed & _
           ",,,," & Num(m.IntTolPct) & "," & IIf(m.IgnoreInteger, "TRUE", "FALSE") & "," & _
           IIf(m.MaxSub > 0, CStr(m.MaxSub), "") & "," & IIf(m.MaxFeasible > 0, CStr(m.MaxFeasible), "") & ")"
    f = "=" & modSolverLib.SolverName("fx.SolveLP") & "(" & refC & ",," & goalText & ","
    If mRows > 0 Then
        f = f & refA & "," & refRel & "," & refB & ","
    Else
        f = f & ",,,"
    End If
    f = f & refLo & ",," & refTy & "," & opts & ",TRUE)"

    Set cell = sh.Cells(1, colF)
    cell.Formula2 = f
    If Not cell.HasSpill Then cell.Calculate
    If cell.HasSpill Then
        v = cell.SpillingToRange.Value2
    Else
        res.Status = -1
        res.Message = "The solve formula returned " & cell.Text & " instead of a result."
        Exit Function
    End If
    If UBound(v, 1) < 4 + n Or UBound(v, 2) < 2 Then
        res.Status = -1
        res.Message = "The solve formula returned an unexpected result."
        Exit Function
    End If

    res.Status = CLng(v(1, 2))
    res.Message = CStr(v(2, 2))
    res.Iterations = CLng(NumOr0(v(4, 2)))
    Select Case res.Status
        Case 0, 3, 14, 15, 16
            res.HasX = True
            ReDim res.X(1 To n)
            For j = 1 To n
                res.X(j) = NumOr0(v(4 + j, 2))
            Next j
            res.Objective = NumOr0(v(3, 2)) + konst
    End Select
End Function

' A number as formula text, "." decimal whatever the locale.
Private Function Num(ByVal d As Double) As String
    Num = Trim$(Str$(d))
End Function
