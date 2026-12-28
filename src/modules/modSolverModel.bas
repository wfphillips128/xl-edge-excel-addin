Attribute VB_Name = "modSolverModel"
' =============================================================================
' modSolverModel - the optimization model of a worksheet, kept in the same
' hidden sheet-level names Excel's Solver add-in uses (solver_opt, solver_adj,
' solver_lhs1 ...). A model built in Excel's Solver opens here filled in, and a
' model saved here still opens in Excel's Solver. No user interface.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' THE NAMES (all hidden, scoped to the sheet). Yes/no values are 1 = yes, 2 = no.
'   solver_opt  objective cell            solver_typ  1 max, 2 min, 3 value of
'   solver_val  the "value of" target     solver_adj  the variable cells
'   solver_num  number of constraints     solver_lhsN / relN / rhsN  constraint N
'       rel: 1 <=, 2 =, 3 >=, 4 integer, 5 binary, 6 all different;
'       an integer or binary constraint stores the word integer / binary as rhs
'   solver_neg  make unconstrained variables non-negative
'   solver_eng  method: 1 Smooth Nonlinear, 2 Simplex LP, 3 Evolutionary
'               (Excel's Solver reads 1 as its own nonlinear method)
'   solver_pre precision, cvg convergence, drv 1 forward / 2 central, itr
'   iterations, msl multistart, ssz population size, rsd random seed, mrt
'   mutation rate, mni "maximum time without improvement" (generations here),
'   rbv require bounds, tol integer optimality AS A FRACTION (0.01 = 1%), rlx
'   ignore integer constraints, nod max subproblems, mip max feasible solutions,
'   scl automatic scaling.
' Names this module does not know (solver_tim, solver_est ...) are left alone.
' One name of XL Edge's own, xle_solver_method, remembers a method Excel's
' Solver has no number for (Nelder-Mead).
' =============================================================================
Option Explicit
Option Private Module

Public Const REL_LE As Long = 1
Public Const REL_EQ As Long = 2
Public Const REL_GE As Long = 3
Public Const REL_INT As Long = 4
Public Const REL_BIN As Long = 5
Public Const REL_DIF As Long = 6

Public Const METHOD_NONLINEAR As String = "nonlinear"
Public Const METHOD_LP As String = "lp"
Public Const METHOD_EVOLUTIONARY As String = "evolutionary"
Public Const METHOD_NELDERMEAD As String = "neldermead"

Private Const METHOD_NAME As String = "xle_solver_method"
Private Const MAX_CONSTRAINTS As Long = 500

Public Type TSolverCon
    lhs As String            ' "$B$5:$B$7" on the model's sheet
    rel As Long              ' REL_...
    rhs As String            ' "10", "$C$5:$C$7", "=formula", or "integer" / "binary"
End Type

Public Type TSolverModel
    Objective As String      ' "$B$10", or "" for "find a feasible point"
    Goal As Long             ' 1 max, 2 min, 3 value of
    ValueOf As Double
    Changing As String       ' "$B$2:$B$4,$D$2"
    NCon As Long
    Cons() As TSolverCon     ' 1 To NCon
    NonNeg As Boolean
    Method As String         ' METHOD_...
    Precision As Double
    Convergence As Double
    Central As Boolean
    MaxIter As Long          ' 0 = the method's own default
    Multistart As Boolean
    PopSize As Long
    Seed As Long
    MutationRate As Double
    MaxNoImprove As Long
    RequireBounds As Boolean
    IntTolPct As Double      ' percent
    IgnoreInteger As Boolean
    MaxSub As Long
    MaxFeasible As Long      ' 0 = no limit
    Scaling As Boolean
End Type


' A new, empty model with the default options.
Public Sub DefaultModel(ByRef m As TSolverModel)
    Dim blank As TSolverModel
    m = blank
    m.Goal = 1
    m.NonNeg = True
    m.Method = METHOD_NONLINEAR
    m.Precision = 0.000001
    m.Convergence = 0.0001
    m.PopSize = 100
    m.MutationRate = 0.075
    m.MaxNoImprove = 30
    m.RequireBounds = True
    m.IntTolPct = 1
    m.MaxSub = 5000
    m.Scaling = True
    ReDim m.Cons(1 To 1)
End Sub

' --- reading -----------------------------------------------------------------

' The sheet's solver_* names, by short name in lower case.
Private Function SolverNames(ByVal ws As Worksheet) As Object
    Dim d As Object, nm As name, s As String, p As Long
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    On Error Resume Next                       ' a broken name must not stop the read
    For Each nm In ws.names
        s = nm.name
        p = InStrRev(s, "!")
        If p > 0 Then s = Mid$(s, p + 1)
        s = LCase$(s)
        If Left$(s, 7) = "solver_" Or s = METHOD_NAME Then Set d(s) = nm
    Next nm
    On Error GoTo 0
    Set SolverNames = d
End Function

Private Function RefersText(ByVal d As Object, ByVal key As String) As String
    If d.Exists(key) Then
        On Error Resume Next
        RefersText = d(key).RefersTo
        On Error GoTo 0
    End If
End Function

' A number from a name holding a constant ("=0.000001"). Val reads the "."
' decimal Excel always uses in RefersTo, whatever the user's locale.
Private Function NameNum(ByVal d As Object, ByVal key As String, ByVal dflt As Double) As Double
    Dim s As String
    s = RefersText(d, key)
    If Left$(s, 1) = "=" Then s = Mid$(s, 2)
    s = Replace(s, """", "")
    If Len(Trim$(s)) = 0 Or Not (s Like "*[0-9]*") Then
        NameNum = dflt
    Else
        NameNum = Val(s)
    End If
End Function

Private Function NameYes(ByVal d As Object, ByVal key As String, ByVal dflt As Boolean) As Boolean
    Dim v As Double
    v = NameNum(d, key, IIf(dflt, 1, 2))
    NameYes = (v = 1)
End Function

' A name's reference as the dialog shows it: "$B$5:$B$7" on the model's sheet,
' "'Other'!$B$5" elsewhere. "" when the name is not a reference.
Private Function NameRef(ByVal d As Object, ByVal key As String, ByVal ws As Worksheet) As String
    Dim r As Range
    If Not d.Exists(key) Then Exit Function
    On Error Resume Next
    Set r = d(key).RefersToRange
    On Error GoTo 0
    If r Is Nothing Then Exit Function
    NameRef = RangeText(r, ws)
End Function

Public Function RangeText(ByVal r As Range, ByVal ws As Worksheet) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    If r.Worksheet.name = ws.name And r.Worksheet.Parent.name = ws.Parent.name Then
        RangeText = r.Address
    Else
        RangeText = "'" & Replace(r.Worksheet.name, "'", "''") & "'!" & r.Address
    End If
End Function

' True when the sheet holds a model (an objective or variable cells).
Public Function ReadModel(ByVal ws As Worksheet, ByRef m As TSolverModel) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim d As Object, i As Long, n As Long, s As String, eng As Long

    DefaultModel m
    Set d = SolverNames(ws)
    If Not (d.Exists("solver_opt") Or d.Exists("solver_adj")) Then Exit Function

    m.Objective = NameRef(d, "solver_opt", ws)
    m.Goal = CLng(NameNum(d, "solver_typ", 1))
    If m.Goal < 1 Or m.Goal > 3 Then m.Goal = 1
    m.ValueOf = NameNum(d, "solver_val", 0)
    m.Changing = NameRef(d, "solver_adj", ws)
    m.NonNeg = NameYes(d, "solver_neg", True)

    n = CLng(NameNum(d, "solver_num", 0))
    If n > MAX_CONSTRAINTS Then n = MAX_CONSTRAINTS
    ReDim m.Cons(1 To IIf(n > 0, n, 1))
    For i = 1 To n
        m.NCon = m.NCon + 1
        With m.Cons(m.NCon)
            .lhs = NameRef(d, "solver_lhs" & i, ws)
            .rel = CLng(NameNum(d, "solver_rel" & i, REL_LE))
            If .rel < REL_LE Or .rel > REL_DIF Then .rel = REL_LE
            Select Case .rel
                Case REL_INT: .rhs = "integer"
                Case REL_BIN: .rhs = "binary"
                Case REL_DIF: .rhs = "AllDifferent"
                Case Else
                    .rhs = NameRef(d, "solver_rhs" & i, ws)
                    If Len(.rhs) = 0 Then
                        s = RefersText(d, "solver_rhs" & i)
                        If Left$(s, 1) = "=" Then s = Mid$(s, 2)
                        If Len(s) = 0 Then s = "0"
                        ' a constant shows as itself (in the user's own decimal
                        ' format); anything else as the formula it is
                        If IsNumericText(s) Then .rhs = CStr(Val(s)) Else .rhs = "=" & s
                    End If
            End Select
        End With
        If Len(m.Cons(m.NCon).lhs) = 0 Then m.NCon = m.NCon - 1     ' an empty or broken row
    Next i

    eng = CLng(NameNum(d, "solver_eng", 1))
    Select Case eng
        Case 2: m.Method = METHOD_LP
        Case 3: m.Method = METHOD_EVOLUTIONARY
        Case Else: m.Method = METHOD_NONLINEAR
    End Select
    s = LCase$(Replace(Replace(RefersText(d, METHOD_NAME), "=", ""), """", ""))
    If s = METHOD_NELDERMEAD And eng = 1 Then m.Method = METHOD_NELDERMEAD

    m.Precision = NameNum(d, "solver_pre", m.Precision)
    m.Convergence = NameNum(d, "solver_cvg", m.Convergence)
    m.Central = (NameNum(d, "solver_drv", 1) = 2)
    m.MaxIter = CLng(NameNum(d, "solver_itr", 0))
    m.Multistart = NameYes(d, "solver_msl", False)
    m.PopSize = CLng(NameNum(d, "solver_ssz", m.PopSize))
    m.Seed = CLng(NameNum(d, "solver_rsd", 0))
    m.MutationRate = NameNum(d, "solver_mrt", m.MutationRate)
    m.MaxNoImprove = CLng(NameNum(d, "solver_mni", m.MaxNoImprove))
    m.RequireBounds = NameYes(d, "solver_rbv", True)
    m.IntTolPct = NameNum(d, "solver_tol", m.IntTolPct / 100) * 100
    m.IgnoreInteger = NameYes(d, "solver_rlx", False)
    m.MaxSub = CLng(NameNum(d, "solver_nod", m.MaxSub))
    m.MaxFeasible = CLng(NameNum(d, "solver_mip", 0))
    m.Scaling = NameYes(d, "solver_scl", True)
    ReadModel = True
End Function

Private Function IsNumericText(ByVal s As String) As Boolean
    ' "1E-06", "-3.5", "100": Val reads the whole text and nothing is left over
    Dim t As String
    t = Trim$(s)
    If Len(t) = 0 Then Exit Function
    If t Like "*[!0-9.Ee+-]*" Then Exit Function
    IsNumericText = (t Like "*[0-9]*")
End Function

' --- writing -----------------------------------------------------------------

' "'Sheet'!" before every area of a local reference ("$B$2:$B$4,$D$2").
Public Function QualifiedRef(ByVal ws As Worksheet, ByVal ref As String) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim parts() As String, i As Long, pre As String
    ref = Trim$(ref)
    If Left$(ref, 1) = "=" Then ref = Mid$(ref, 2)
    If InStr(ref, "!") > 0 Then
        QualifiedRef = ref
        Exit Function
    End If
    pre = "'" & Replace(ws.name, "'", "''") & "'!"
    parts = Split(ref, ",")
    For i = LBound(parts) To UBound(parts)
        parts(i) = pre & Trim$(parts(i))
    Next i
    QualifiedRef = Join(parts, ",")
End Function

Private Sub PutName(ByVal ws As Worksheet, ByVal key As String, ByVal refText As String)
    On Error Resume Next
    ws.names(key).Delete
    On Error GoTo 0
    ws.names.Add name:=key, RefersTo:=refText, Visible:=False
End Sub

Private Sub DropName(ByVal ws As Worksheet, ByVal key As String)
    On Error Resume Next
    ws.names(key).Delete
    On Error GoTo 0
End Sub

' A number as a RefersTo constant, in the "." format Excel stores.
Private Function NumRef(ByVal v As Double) As String
    NumRef = "=" & Trim$(Str$(v))
End Function

Private Function YesRef(ByVal v As Boolean) As String
    YesRef = IIf(v, "=1", "=2")
End Function

' The right-hand side as a RefersTo: a number, a reference, or a formula.
Public Function RhsRefersTo(ByVal ws As Worksheet, ByVal rel As Long, ByVal rhs As String) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim v As Double
    Select Case rel
        Case REL_INT: RhsRefersTo = "=integer"
        Case REL_BIN: RhsRefersTo = "=binary"
        Case REL_DIF: RhsRefersTo = "=AllDifferent"
        Case Else
            rhs = Trim$(rhs)
            If Left$(rhs, 1) = "=" Then
                RhsRefersTo = rhs
            ElseIf modModernUI.ReadNumber(rhs, v) Then
                RhsRefersTo = NumRef(v)
            Else
                RhsRefersTo = "=" & QualifiedRef(ws, rhs)
            End If
    End Select
End Function

' Save the model into the sheet's names, the way Excel's Solver does.
Public Sub WriteModel(ByVal ws As Worksheet, ByRef m As TSolverModel)
    Dim d As Object, i As Long, oldN As Long, eng As Long

    Set d = SolverNames(ws)
    oldN = CLng(NameNum(d, "solver_num", 0))

    If Len(m.Objective) > 0 Then
        PutName ws, "solver_opt", "=" & QualifiedRef(ws, m.Objective)
    Else
        DropName ws, "solver_opt"
    End If
    PutName ws, "solver_typ", "=" & m.Goal
    PutName ws, "solver_val", NumRef(m.ValueOf)
    If Len(m.Changing) > 0 Then PutName ws, "solver_adj", "=" & QualifiedRef(ws, m.Changing)

    PutName ws, "solver_num", "=" & m.NCon
    For i = 1 To m.NCon
        PutName ws, "solver_lhs" & i, "=" & QualifiedRef(ws, m.Cons(i).lhs)
        PutName ws, "solver_rel" & i, "=" & m.Cons(i).rel
        PutName ws, "solver_rhs" & i, RhsRefersTo(ws, m.Cons(i).rel, m.Cons(i).rhs)
    Next i
    ' rows left over from a longer model
    i = m.NCon + 1
    Do While i <= oldN Or d.Exists("solver_lhs" & i)
        DropName ws, "solver_lhs" & i
        DropName ws, "solver_rel" & i
        DropName ws, "solver_rhs" & i
        i = i + 1
        If i > MAX_CONSTRAINTS + 1 Then Exit Do
    Loop

    PutName ws, "solver_neg", YesRef(m.NonNeg)
    Select Case m.Method
        Case METHOD_LP: eng = 2
        Case METHOD_EVOLUTIONARY: eng = 3
        Case Else: eng = 1
    End Select
    PutName ws, "solver_eng", "=" & eng
    PutName ws, METHOD_NAME, "=""" & m.Method & """"
    PutName ws, "solver_pre", NumRef(m.Precision)
    PutName ws, "solver_cvg", NumRef(m.Convergence)
    PutName ws, "solver_drv", IIf(m.Central, "=2", "=1")
    If m.MaxIter > 0 Then PutName ws, "solver_itr", "=" & m.MaxIter
    PutName ws, "solver_msl", YesRef(m.Multistart)
    PutName ws, "solver_ssz", "=" & m.PopSize
    PutName ws, "solver_rsd", "=" & m.Seed
    PutName ws, "solver_mrt", NumRef(m.MutationRate)
    PutName ws, "solver_mni", "=" & m.MaxNoImprove
    PutName ws, "solver_rbv", YesRef(m.RequireBounds)
    PutName ws, "solver_tol", NumRef(m.IntTolPct / 100)
    PutName ws, "solver_rlx", YesRef(m.IgnoreInteger)
    PutName ws, "solver_nod", "=" & m.MaxSub
    If m.MaxFeasible > 0 Then PutName ws, "solver_mip", "=" & m.MaxFeasible
    PutName ws, "solver_scl", YesRef(m.Scaling)
    If Not d.Exists("solver_ver") Then PutName ws, "solver_ver", "=3"
End Sub

' --- constraints -------------------------------------------------------------

Public Function RelSymbol(ByVal rel As Long) As String
    Select Case rel
        Case REL_LE: RelSymbol = "<="
        Case REL_EQ: RelSymbol = "="
        Case REL_GE: RelSymbol = ">="
        Case REL_INT: RelSymbol = "int"
        Case REL_BIN: RelSymbol = "bin"
        Case REL_DIF: RelSymbol = "dif"
    End Select
End Function

' One line of the constraint list: "$B$5:$B$7 <= $C$5:$C$7".
Public Function ConText(ByRef c As TSolverCon) As String
    ConText = c.lhs & " " & RelSymbol(c.rel) & " " & c.rhs
End Function

Public Sub AddConstraint(ByRef m As TSolverModel, ByVal lhs As String, ByVal rel As Long, ByVal rhs As String)
    m.NCon = m.NCon + 1
    If m.NCon > UBound(m.Cons) Then ReDim Preserve m.Cons(1 To m.NCon)
    m.Cons(m.NCon).lhs = lhs
    m.Cons(m.NCon).rel = rel
    m.Cons(m.NCon).rhs = rhs
End Sub

Public Sub DeleteConstraint(ByRef m As TSolverModel, ByVal idx As Long)
    Dim i As Long
    If idx < 1 Or idx > m.NCon Then Exit Sub
    For i = idx To m.NCon - 1
        m.Cons(i) = m.Cons(i + 1)
    Next i
    m.NCon = m.NCon - 1
End Sub

' --- checks ------------------------------------------------------------------

' A reference typed in the dialog as a Range ("$B$5", "'Other'!B5:B7"), or
' Nothing.
Public Function RefRange(ByVal ws As Worksheet, ByVal ref As String) As Range
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    ref = Trim$(ref)
    If Left$(ref, 1) = "=" Then ref = Mid$(ref, 2)
    If Len(ref) = 0 Then Exit Function
    On Error Resume Next
    If InStr(ref, "!") > 0 Then
        Set RefRange = Application.Range(QualifiedBook(ws, ref))
    Else
        Set RefRange = ws.Range(ref)
    End If
    On Error GoTo 0
End Function

' "'Other'!$B$5" -> "'[Book.xlsx]Other'!$B$5", so Application.Range finds the
' sheet in THIS workbook and not the active one.
Private Function QualifiedBook(ByVal ws As Worksheet, ByVal ref As String) As String
    Dim p As Long, sh As String
    p = InStrRev(ref, "!")
    sh = Left$(ref, p - 1)
    If Left$(sh, 1) = "'" Then sh = Mid$(sh, 2, Len(sh) - 2)
    sh = Replace(sh, "''", "'")
    If InStr(sh, "[") > 0 Then
        QualifiedBook = ref
    Else
        QualifiedBook = "'[" & Replace(ws.Parent.name, "'", "''") & "]" & Replace(sh, "'", "''") & "'" & Mid$(ref, p)
    End If
End Function

' What is wrong with a model before it can be solved, or "".
Public Function ModelProblem(ByVal ws As Worksheet, ByRef m As TSolverModel) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim r As Range, i As Long, c As Range
    If Len(m.Objective) > 0 Then
        Set r = RefRange(ws, m.Objective)
        If r Is Nothing Then ModelProblem = "The objective '" & m.Objective & "' is not a cell reference.": Exit Function
        If r.CountLarge <> 1 Then ModelProblem = "The objective must be a single cell.": Exit Function
        If r.Worksheet.name <> ws.name Then ModelProblem = "The objective must be on the sheet " & ws.name & ".": Exit Function
    ElseIf m.Goal <> 3 And m.NCon = 0 Then
        ModelProblem = "Choose an objective cell, or add constraints for a feasible point."
        Exit Function
    End If
    If Len(m.Changing) = 0 Then ModelProblem = "Choose the variable cells.": Exit Function
    Set r = RefRange(ws, m.Changing)
    If r Is Nothing Then ModelProblem = "The variable cells '" & m.Changing & "' are not a reference.": Exit Function
    If r.Worksheet.name <> ws.name Then ModelProblem = "The variable cells must be on the sheet " & ws.name & ".": Exit Function
    For Each c In r.Cells
        If c.HasFormula Then
            ModelProblem = "The variable cell " & c.Address(False, False) & " holds a formula. Variable cells must hold numbers."
            Exit Function
        End If
    Next c
    For i = 1 To m.NCon
        If RefRange(ws, m.Cons(i).lhs) Is Nothing Then
            ModelProblem = "Constraint " & i & ": '" & m.Cons(i).lhs & "' is not a cell reference."
            Exit Function
        End If
        If m.Cons(i).rel = REL_DIF Then
            ModelProblem = "Constraint " & i & " is an AllDifferent constraint, which the LAMBDA Solver does not support."
            Exit Function
        End If
    Next i
End Function

'#TEST-HOOKS-BEGIN  (removed from release builds by toolsuild.py)
' Tests only: read the sheet's model, save it straight back as the dialog's
' Close does, read it again, and return it as text.
Public Function TestHook_ResaveModel(ByVal ws As Worksheet) As String
    Dim m As TSolverModel, i As Long, s As String
    If Not ReadModel(ws, m) Then Exit Function
    WriteModel ws, m
    If Not ReadModel(ws, m) Then Exit Function
    s = m.Objective & "|" & m.Goal & "|" & Trim$(Str$(m.ValueOf)) & "|" & m.Changing & "|" & m.NonNeg & _
        "|" & m.Method & "|" & Trim$(Str$(m.IntTolPct)) & "|" & m.MaxSub
    For i = 1 To m.NCon
        s = s & "|" & ConText(m.Cons(i))
    Next i
    TestHook_ResaveModel = s
End Function
'#TEST-HOOKS-END
