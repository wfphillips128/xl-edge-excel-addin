Attribute VB_Name = "modSolverCompile"
' =============================================================================
' modSolverCompile - turns a worksheet's Solver model into Solver LAMBDA calls.
' No user interface.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' WHAT IT DOES. The nonlinear methods need the objective and constraints as
' functions of x, LAMBDA(x_, ...), not as cells. This module reads the formulas
' between the objective (and constraint) cells and the variable cells and writes
' them out as one LAMBDA:
'   - a variable cell becomes INDEX(x_, k)
'   - a cell whose value depends on a variable becomes a LET binding, named
'     s<sheet number>_<address> (s1_E13), in dependency order
'   - every other cell stays a live reference ('Sheet'!$B$4), so the result
'     still follows the inputs of the model
' The result is an ordinary formula. The dialog evaluates it once to solve; the
' result form can also write it into a cell as a live formula.
'
' WHAT IT REFUSES, with a plain message, rather than guess:
'   - INDIRECT and OFFSET anywhere the model's formulas reach: what they point
'     at cannot be seen in the formula text
'   - functions that need a RANGE (SUMIF, COUNTIF, ROW, SUBTOTAL ...) given cells
'     that depend on the variables: once compiled those cells are values, not
'     a range (SUMPRODUCT or FILTER do the same job and accept values)
'   - RAND and friends in the model: the objective would change on every call
'   - circular references, implicit intersection (@) of a changing range, and
'     a changing range of more than 5,000 cells
'   - a result longer than Excel's 8,192-character formula limit
' Excel allows at most 126 names in one LET, so the bindings are nested in
' blocks of 100 (tested 2026-12-10: 150 pairs in one LET fail, nested blocks work).
'
' A reference is read from the formula text (Range.Formula2, English syntax)
' by a small tokenizer that knows strings, array constants, quoted sheet names,
' external workbooks, structured references and spill references (A1#).
' =============================================================================
Option Explicit
Option Private Module

Public Type TCompiled
    Objective As String      ' LAMBDA(x_, ...)
    Constraints As String    ' LAMBDA(x_, ...) or "" when there are no constraint rows
    Relations As String      ' {1;3;...} relation codes per row, or ""
    StartX As String         ' starting values, a column
    Lower As String          ' bounds, per variable
    Upper As String          ' "" when no variable has an upper bound
    IntType As String        ' {"";"int";...} or "" when no variable is integer
    NVar As Long
    NRows As Long
    Names As Long            ' LET names and x_ in the text, for the stored length
End Type

Public Const X_NAME As String = "x_"
Private Const MAX_RANGE_CELLS As Long = 5000
Private Const LET_BLOCK As Long = 100
Private Const STORED_PREFIX As Long = 6      ' Excel stores each LET name as _xlpm.name
Private Const ERR_REFUSE As Long = vbObjectError + 910

Private mWb As Workbook
Private mModelSheet As Worksheet
Private mVar As Object        ' cell key -> variable number
Private mDep As Object        ' cell key -> depends on a variable (memo)
Private mChecking As Object   ' cell keys being checked (cycle guard)
Private mSheetNo As Object    ' sheet name -> number for LET names
Private mVarR As Range        ' the variable cells
' one LAMBDA being built
Private mBound As Object      ' cell key -> True once bound
Private mBinding As Object    ' cell keys being bound (cycle guard)
Private mPairs As Collection  ' "name, expression" in dependency order
Private mNames As Long


' --- the public entry point -------------------------------------------------

' Compile the model on ws. live: the starting values refer to the variable cells
' (for a formula left on the sheet) instead of being today's values. True on
' success; otherwise why says what the compiler cannot handle.
Public Function CompileModel(ByVal ws As Worksheet, ByRef m As TSolverModel, ByVal live As Boolean, _
                             ByRef c As TCompiled, ByRef why As String) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim blank As TCompiled, vars As Range, cell As Range, n As Long
    Dim lowT() As Collection, upT() As Collection, hasLower() As Boolean, isInt() As Boolean, isBin() As Boolean
    Dim rows As New Collection, rels As New Collection, j As Long, s As String

    c = blank
    why = ""
    On Error GoTo Refused
    Set mWb = ws.Parent
    Set mModelSheet = ws
    Set mVar = NewDict(): Set mDep = NewDict(): Set mChecking = NewDict(): Set mSheetNo = NewDict()

    Set vars = modSolverModel.RefRange(ws, m.Changing)
    Set mVarR = vars
    mNames = 0
    For Each cell In vars.Cells
        n = n + 1
        mVar(CellKey(cell)) = n
    Next cell
    c.NVar = n
    ReDim lowT(1 To n): ReDim upT(1 To n): ReDim hasLower(1 To n): ReDim isInt(1 To n): ReDim isBin(1 To n)
    For j = 1 To n
        Set lowT(j) = New Collection
        Set upT(j) = New Collection
    Next j

    ' --- the objective
    BeginLambda
    If Len(m.Objective) > 0 Then
        s = CellExpr(modSolverModel.RefRange(ws, m.Objective))
    Else
        s = "0"
    End If
    c.Objective = EndLambda(s)

    ' --- constraints: bounds on variables, and rows for everything else
    BeginLambda
    BuildConstraints ws, m, rows, rels, lowT, upT, hasLower, isInt, isBin
    c.NRows = rows.count
    If rows.count > 0 Then
        c.Constraints = EndLambda(StackColumn(rows))
        c.Relations = "{" & JoinCol(rels, ";") & "}"
    End If

    ' --- bounds, integer types, starting values
    c.Lower = BoundText(lowT, "MAX", hasLower, m.NonNeg, "0", "-1E+30")
    c.Upper = BoundText(upT, "MIN", hasLower, False, "", "1E+30")
    If c.Upper = BoundAll(n, "1E+30") Then c.Upper = ""
    For j = 1 To n
        If isInt(j) Then c.IntType = "x"
    Next j
    If Len(c.IntType) > 0 Then
        c.IntType = ""
        For j = 1 To n
            c.IntType = c.IntType & IIf(j > 1, ";", "") & IIf(isBin(j), """bin""", IIf(isInt(j), """int""", """"""))
        Next j
        c.IntType = "{" & c.IntType & "}"
    End If
    c.StartX = StartText(vars, live)
    c.Names = mNames
    CompileModel = True
    Exit Function

Refused:
    If Err.Number = ERR_REFUSE Then
        why = Err.description
    Else
        why = "The model could not be read: " & Err.description
    End If
End Function

' The full call, without the leading "=". fn: "fx.SolveNonlinear" etc.
Public Function BuildCall(ByVal fn As String, ByRef m As TSolverModel, ByRef c As TCompiled, _
                          ByVal info As String) As String
    Dim goal As String, s As String
    Select Case m.Goal
        Case 2: goal = """min"""
        Case 3: goal = Num(m.ValueOf)
        Case Else: goal = """max"""
    End Select
    s = modSolverLib.SolverName(fn) & "(" & c.Objective & "," & c.StartX & "," & goal & ","
    If c.NRows > 0 Then
        s = s & c.Constraints & "," & c.Relations & ",,"
    Else
        s = s & ",,,"
    End If
    s = s & c.Lower & "," & c.Upper & "," & c.IntType & "," & OptionsText(m) & "," & info & ")"
    BuildCall = s
End Function

' Roughly the length Excel will store: every LET name and x_ gains "_xlpm.".
Public Function StoredLength(ByVal callText As String, ByRef c As TCompiled) As Long
    StoredLength = Len(callText) + 1 + STORED_PREFIX * c.Names
End Function

Public Function OptionsText(ByRef m As TSolverModel) As String
    ' Precision, Convergence, Derivatives, MaxIterations, Multistart,
    ' PopulationSize, Seed, MutationRate, MaxNoImprove, RequireBounds,
    ' IntegerOptimality, IgnoreInteger, MaxSubproblems, MaxFeasible, Scaling
    OptionsText = modSolverLib.SolverName("fx.SolveOptions") & "(" & Num(m.Precision) & "," & _
        Num(m.Convergence) & "," & IIf(m.Central, """central""", """forward""") & "," & _
        IIf(m.MaxIter > 0, CStr(m.MaxIter), "") & "," & TF(m.Multistart) & "," & m.PopSize & "," & _
        m.Seed & "," & Num(m.MutationRate) & "," & m.MaxNoImprove & "," & TF(m.RequireBounds) & "," & _
        Num(m.IntTolPct) & "," & TF(m.IgnoreInteger) & "," & IIf(m.MaxSub > 0, CStr(m.MaxSub), "") & "," & _
        IIf(m.MaxFeasible > 0, CStr(m.MaxFeasible), "") & "," & TF(m.Scaling) & ")"
End Function

' The library function for a method.
Public Function MethodFunction(ByVal meth As String) As String
    Select Case meth
        Case METHOD_LP: MethodFunction = "fx.SolveLP"
        Case METHOD_EVOLUTIONARY: MethodFunction = "fx.SolveEvolutionary"
        Case METHOD_NELDERMEAD: MethodFunction = "fx.SolveNelderMead"
        Case Else: MethodFunction = "fx.SolveNonlinear"
    End Select
End Function


' --- constraints ---------------------------------------------------------------

Private Sub BuildConstraints(ByVal ws As Worksheet, ByRef m As TSolverModel, ByVal rows As Collection, _
                             ByVal rels As Collection, ByRef lowT() As Collection, ByRef upT() As Collection, _
                             ByRef hasLower() As Boolean, ByRef isInt() As Boolean, ByRef isBin() As Boolean)
    Dim k As Long, lhs As Range, cell As Range, rhsR As Range, rhsCells() As Range, i As Long
    Dim rhsText As String, v As Double, rhsE As String, lhsE As String, key As String
    Dim kind As Long, j As Long, indep As Boolean

    For k = 1 To m.NCon
        Set lhs = modSolverModel.RefRange(ws, m.Cons(k).lhs)
        Select Case m.Cons(k).rel
            Case REL_INT, REL_BIN
                For Each cell In lhs.Cells
                    key = CellKey(cell)
                    If Not mVar.Exists(key) Then Refuse "Constraint " & k & ": an integer or binary " & _
                        "constraint must be on variable cells, and " & cell.Address(False, False) & " is not one."
                    j = mVar(key)
                    isInt(j) = True
                    If m.Cons(k).rel = REL_BIN Then isBin(j) = True: hasLower(j) = True
                Next cell
            Case REL_DIF
                Refuse "Constraint " & k & " is an AllDifferent constraint, which the LAMBDA Solver does not support."
            Case Else
                rhsText = Trim$(m.Cons(k).rhs)
                ' kind 1 number, 2 one cell for all, 3 cell per cell, 4 formula
                If Left$(rhsText, 1) = "=" Then
                    kind = 4
                ElseIf modModernUI.ReadNumber(rhsText, v) Then
                    kind = 1
                Else
                    Set rhsR = modSolverModel.RefRange(ws, rhsText)
                    If rhsR Is Nothing Then Refuse "Constraint " & k & ": the right side '" & rhsText & _
                        "' is not a number, a cell reference or a formula."
                    If rhsR.CountLarge = 1 Then
                        kind = 2
                    ElseIf rhsR.CountLarge = lhs.CountLarge Then
                        kind = 3
                        ReDim rhsCells(1 To rhsR.CountLarge)
                        i = 0
                        For Each cell In rhsR.Cells
                            i = i + 1
                            Set rhsCells(i) = cell
                        Next cell
                    Else
                        Refuse "Constraint " & k & ": the right side must be one cell, or the same number " & _
                               "of cells as the left side."
                    End If
                End If

                i = 0
                For Each cell In lhs.Cells
                    i = i + 1
                    Select Case kind
                        Case 1: rhsE = Num(v): indep = True
                        Case 2: indep = Not Depends(rhsR): rhsE = CellExpr(rhsR)
                        Case 3: indep = Not Depends(rhsCells(i)): rhsE = CellExpr(rhsCells(i))
                        Case 4: indep = Not FormulaDepends(rhsText, ws): rhsE = "(" & Translate(rhsText, ws) & ")"
                    End Select
                    key = CellKey(cell)
                    If mVar.Exists(key) And indep Then
                        ' a bound on one variable
                        j = mVar(key)
                        If m.Cons(k).rel <> REL_LE Then lowT(j).Add rhsE: hasLower(j) = True
                        If m.Cons(k).rel <> REL_GE Then upT(j).Add rhsE
                    Else
                        If mVar.Exists(key) And m.Cons(k).rel <> REL_LE Then hasLower(mVar(key)) = True
                        lhsE = CellExpr(cell)
                        rows.Add lhsE & "-" & IIf(kind = 1 And v >= 0, rhsE, "(" & rhsE & ")")
                        rels.Add CStr(m.Cons(k).rel)
                    End If
                Next cell
        End Select
    Next k
End Sub

' One bound per variable as formula text: a column of numbers {0;0;-1E+30}, or
' VSTACK(...) when a bound is a live reference.
Private Function BoundText(ByRef terms() As Collection, ByVal combine As String, ByRef hasLower() As Boolean, _
                           ByVal nonNeg As Boolean, ByVal dfltNonNeg As String, ByVal dfltFree As String) As String
    Dim j As Long, t As String, allNum As Boolean, parts As New Collection, v As Double
    allNum = True
    For j = LBound(terms) To UBound(terms)
        Select Case terms(j).count
            Case 0
                If nonNeg And Not hasLower(j) And Len(dfltNonNeg) > 0 Then t = dfltNonNeg Else t = dfltFree
            Case 1
                t = terms(j)(1)
            Case Else
                t = combine & "(" & JoinCol(terms(j), ",") & ")"
        End Select
        If Not IsPlainNumber(t) Then allNum = False
        parts.Add t
    Next j
    If parts.count = 1 Then
        BoundText = parts(1)
    ElseIf allNum Then
        BoundText = "{" & JoinCol(parts, ";") & "}"
    Else
        BoundText = "VSTACK(" & JoinCol(parts, ",") & ")"
    End If
End Function

Private Function BoundAll(ByVal n As Long, ByVal t As String) As String
    Dim j As Long, s As String
    If n = 1 Then BoundAll = t: Exit Function
    For j = 1 To n
        s = s & IIf(j > 1, ";", "") & t
    Next j
    BoundAll = "{" & s & "}"
End Function

Private Function StartText(ByVal vars As Range, ByVal live As Boolean) As String
    Dim a As Range, parts As New Collection, c As Range, s As String
    If live Then
        For Each a In vars.Areas
            parts.Add "TOCOL(" & AbsRef(a) & ")"
        Next a
        If parts.count = 1 Then StartText = parts(1) Else StartText = "VSTACK(" & JoinCol(parts, ",") & ")"
    Else
        For Each c In vars.Cells
            s = s & IIf(Len(s) > 0, ";", "") & Num(NumOr0(c.Value2))
        Next c
        StartText = "{" & s & "}"
    End If
End Function


' --- dependency ----------------------------------------------------------------

' Does this cell's value change when a variable changes?
Private Function Depends(ByVal cell As Range) As Boolean
    Dim key As String, d As Boolean, a As Range
    key = CellKey(cell)
    If mVar.Exists(key) Then Depends = True: Exit Function
    If mDep.Exists(key) Then Depends = mDep(key): Exit Function
    If cell.Parent.Parent.name <> mWb.name Then Exit Function
    If cell.HasSpill Then                         ' part of a spill: its value comes from the anchor
        Set a = cell.SpillParent
        If a.Address <> cell.Address Then
            d = Depends(a)
            mDep(key) = d
            Depends = d
            Exit Function
        End If
    End If
    If Not cell.HasFormula Then mDep(key) = False: Exit Function
    If mChecking.Exists(key) Then Refuse "The model has a circular reference at " & Nice(cell) & "."
    mChecking(key) = True
    d = FormulaDepends(cell.Formula2, cell.Worksheet)
    mChecking.Remove key
    mDep(key) = d
    Depends = d
End Function

' Does any cell of the range change with a variable? Only cells that hold
' formulas (or are part of a spill) are looked at, so a large block of data
' costs nothing.
Private Function RangeDepends(ByVal rg As Range) As Boolean
    Dim u As Range, fc As Range, c As Range, sp As Variant, varR As Range
    If rg.CountLarge = 1 Then RangeDepends = Depends(rg): Exit Function
    If rg.Worksheet.Parent.name <> mWb.name Then Exit Function
    If rg.Worksheet.name = mModelSheet.name Then
        Set varR = VarRange()
        If Not varR Is Nothing Then
            If Not Intersect(rg, varR) Is Nothing Then RangeDepends = True: Exit Function
        End If
    End If
    Set u = Intersect(rg, rg.Worksheet.UsedRange)
    If u Is Nothing Then Exit Function
    If u.CountLarge = 1 Then RangeDepends = Depends(u): Exit Function
    On Error Resume Next
    Set fc = u.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0
    If Not fc Is Nothing Then
        For Each c In fc.Cells
            If Depends(c) Then RangeDepends = True: Exit Function
        Next c
    End If
    sp = u.HasSpill                               ' Null when only some cells spill
    If IsNull(sp) Then
        For Each c In u.Cells
            If c.HasSpill Then
                If Depends(c) Then RangeDepends = True: Exit Function
            End If
        Next c
    ElseIf sp Then
        For Each c In u.Cells
            If Depends(c) Then RangeDepends = True: Exit Function
        Next c
    End If
End Function

Private Function VarRange() As Range
    Set VarRange = mVarR
End Function

' Does a formula's value depend on a variable? Refuses INDIRECT / OFFSET.
Private Function FormulaDepends(ByVal f As String, ByVal host As Worksheet) As Boolean
    Dim toks As Collection, t As Variant, rg As Range, spill As Boolean, nm As name, fname As String
    Set toks = Tokenize(f)
    For Each t In toks
        Select Case t(0)
            Case "f"
                fname = BareFunction(CStr(t(1)))
                If fname = "INDIRECT" Or fname = "OFFSET" Then Refuse "The model uses " & fname & _
                    ", whose target cannot be read from the formula. Use INDEX instead."
            Case "r", "s", "n"
                If ResolveToken(t, host, rg, spill, nm) Then
                    If RangeDepends(rg) Then FormulaDepends = True
                ElseIf Not nm Is Nothing Then
                    If FormulaDepends(nm.RefersTo, host) Then FormulaDepends = True
                End If
        End Select
        If FormulaDepends Then Exit Function
    Next t
End Function


' --- building one LAMBDA -------------------------------------------------------

Private Sub BeginLambda()
    Set mBound = NewDict()
    Set mBinding = NewDict()
    Set mPairs = New Collection
End Sub

' LAMBDA(x_, LET(pairs..., result)), with the pairs nested in blocks.
Private Function EndLambda(ByVal result As String) As String
    Dim body As String, i As Long, first As Long, s As String
    mNames = mNames + 1                            ' the parameter
    body = result
    If mPairs.count > 0 Then
        first = ((mPairs.count - 1) \ LET_BLOCK) * LET_BLOCK + 1
        Do
            s = ""
            For i = first To IIf(first + LET_BLOCK - 1 < mPairs.count, first + LET_BLOCK - 1, mPairs.count)
                s = s & mPairs(i) & ","
            Next i
            body = "LET(" & s & body & ")"
            first = first - LET_BLOCK
        Loop While first >= 1
    End If
    EndLambda = "LAMBDA(" & X_NAME & "," & body & ")"
End Function

' The expression for one cell inside the LAMBDA being built.
Private Function CellExpr(ByVal cell As Range) As String
    Dim key As String, a As Range
    key = CellKey(cell)
    If mVar.Exists(key) Then
        CellExpr = "INDEX(" & X_NAME & "," & mVar(key) & ")"
        mNames = mNames + 1
        Exit Function
    End If
    If Not Depends(cell) Then
        CellExpr = AbsRef(cell)
        Exit Function
    End If
    If cell.HasSpill Then
        Set a = cell.SpillParent
        Bind a
        CellExpr = "INDEX(" & LetName(a) & "," & (cell.Row - a.Row + 1) & "," & (cell.Column - a.Column + 1) & ")"
    Else
        Bind cell
        CellExpr = LetName(cell)
    End If
    mNames = mNames + 1
End Function

' Make sure a dependent formula cell has its LET binding (and its own
' dependencies, first).
Private Sub Bind(ByVal cell As Range)
    Dim key As String, body As String
    key = CellKey(cell)
    If mBound.Exists(key) Then Exit Sub
    If mBinding.Exists(key) Then Refuse "The model has a circular reference at " & Nice(cell) & "."
    mBinding(key) = True
    body = Translate(cell.Formula2, cell.Worksheet)
    mBinding.Remove key
    mBound(key) = True
    mPairs.Add LetName(cell) & "," & body
    mNames = mNames + 1
End Sub

' A formula rewritten for the LAMBDA: every reference replaced as described at
' the top of the module.
Private Function Translate(ByVal f As String, ByVal host As Worksheet) As String
    Dim toks As Collection, t As Variant, out As String, stack As New Collection, pending As String
    Dim rg As Range, spill As Boolean, nm As name, fname As String, inner As String, prevAt As Boolean

    Set toks = Tokenize(f)
    For Each t In toks
        Select Case t(0)
            Case "f"
                fname = BareFunction(CStr(t(1)))
                Select Case fname
                    Case "INDIRECT", "OFFSET"
                        Refuse "The model uses " & fname & ", whose target cannot be read from the formula. " & _
                               "Use INDEX instead."
                    Case "RAND", "RANDBETWEEN", "RANDARRAY"
                        Refuse "The model uses " & fname & ": its value changes every time it is calculated, " & _
                               "so there is nothing fixed to optimize."
                End Select
                pending = fname
                out = out & t(1)
            Case "t"
                If t(1) = "(" Then
                    stack.Add pending
                    pending = ""
                ElseIf t(1) = ")" Then
                    If stack.count > 0 Then stack.Remove stack.count
                End If
                If t(1) <> " " Then prevAt = (t(1) = "@")
                out = out & t(1)
            Case "x"
                out = out & t(1)
                prevAt = False
            Case Else                                 ' r, s, n: a reference or a name
                inner = ""
                If stack.count > 0 Then inner = stack(stack.count)
                If ResolveToken(t, host, rg, spill, nm) Then
                    out = out & RangeExpr(rg, spill, inner, prevAt, CStr(t(1)))
                ElseIf Not nm Is Nothing Then
                    If FormulaDepends(nm.RefersTo, host) Then Refuse "The name " & nm.name & _
                        " is a formula that depends on the variable cells. Point the model's formulas at cells instead."
                    out = out & QualifiedName(nm)
                Else
                    out = out & t(1)                  ' a LET or LAMBDA name of the user's own, TRUE, FALSE
                End If
                prevAt = False
        End Select
    Next t
    Translate = out
End Function

' The expression for a referenced range inside the LAMBDA.
Private Function RangeExpr(ByVal rg As Range, ByVal spill As Boolean, ByVal inner As String, _
                           ByVal prevAt As Boolean, ByVal original As String) As String
    Dim r As Long, c As Long, rowS As String, s As String, a As Range
    If rg.Worksheet.Parent.name <> mWb.name Then RangeExpr = original: Exit Function
    If Not RangeDepends(rg) Then
        If spill Then RangeExpr = AbsRef(rg.Cells(1, 1)) & "#" Else RangeExpr = AbsRef(rg)
        Exit Function
    End If
    If NeedsRange(inner) Then Refuse inner & " needs a range, and in this model it is given cells that " & _
        "change with the variables. Use SUMPRODUCT or FILTER instead (" & Nice(rg) & ")."
    If spill Then
        Set a = rg.Cells(1, 1)
        Bind a
        mNames = mNames + 1
        RangeExpr = LetName(a)
        Exit Function
    End If
    If rg.CountLarge = 1 Then RangeExpr = CellExpr(rg): Exit Function
    If prevAt Then Refuse "The model uses implicit intersection (@) on " & Nice(rg) & _
        ", which changes with the variables."
    If rg.Areas.count > 1 Then Refuse "The model uses a multi-area range (" & Nice(rg) & _
        ") that changes with the variables."
    If rg.CountLarge > MAX_RANGE_CELLS Then Refuse "The range " & Nice(rg) & " changes with the variables " & _
        "and has more than " & Format$(MAX_RANGE_CELLS, "#,##0") & " cells."
    If rg.rows.count = 1 Or rg.Columns.count = 1 Then
        For Each a In rg.Cells
            s = s & IIf(Len(s) > 0, ",", "") & CellExpr(a)
        Next a
        RangeExpr = IIf(rg.rows.count = 1, "HSTACK(", "VSTACK(") & s & ")"
    Else
        For r = 1 To rg.rows.count
            rowS = ""
            For c = 1 To rg.Columns.count
                rowS = rowS & IIf(c > 1, ",", "") & CellExpr(rg.Cells(r, c))
            Next c
            s = s & IIf(r > 1, ",", "") & "HSTACK(" & rowS & ")"
        Next r
        RangeExpr = "VSTACK(" & s & ")"
    End If
End Function

Private Function NeedsRange(ByVal fname As String) As Boolean
    Select Case fname
        Case "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", _
             "ROW", "COLUMN", "CELL", "ISREF", "AREAS", "SUBTOTAL", "AGGREGATE", "COUNTBLANK", "TABLE"
            NeedsRange = True
    End Select
End Function


' --- references ----------------------------------------------------------------

' A token as a Range in this workbook. False when it is not one: then nm is the
' defined name it is (a constant or formula name), or Nothing (a LET name,
' TRUE, a reference to another workbook ...).
Private Function ResolveToken(ByVal t As Variant, ByVal host As Worksheet, ByRef rg As Range, _
                              ByRef spill As Boolean, ByRef nm As name) As Boolean
    Dim s As String, p As Long, sh As String, addr As String, ws As Worksheet, v As Variant
    Set rg = Nothing
    Set nm = Nothing
    spill = False
    s = CStr(t(1))
    On Error Resume Next
    Select Case t(0)
        Case "r"
            If Right$(s, 1) = "#" Then spill = True: s = Left$(s, Len(s) - 1)
            p = InStrRev(s, "!")
            If p > 0 Then
                sh = Left$(s, p - 1)
                addr = Mid$(s, p + 1)
                If Left$(sh, 1) = "'" Then sh = Replace(Mid$(sh, 2, Len(sh) - 2), "''", "'")
                If InStr(sh, "]") > 0 Then Exit Function        ' another workbook
                Set ws = mWb.Worksheets(sh)
            Else
                addr = s
                Set ws = host
            End If
            If ws Is Nothing Then Exit Function
            Set rg = ws.Range(addr)
        Case "s"
            Set v = host.Evaluate(s)                ' a structured reference, if it is one
            If TypeName(v) = "Range" Then Set rg = v
        Case "n"
            If UCase$(s) = "TRUE" Or UCase$(s) = "FALSE" Then Exit Function
            Set nm = host.names(s)
            If nm Is Nothing Then Set nm = mWb.names(s)
            If Not nm Is Nothing Then
                Set rg = nm.RefersToRange
                If Not rg Is Nothing Then Set nm = Nothing
            End If
    End Select
    On Error GoTo 0
    If Not rg Is Nothing Then
        If spill Then
            If rg.Cells(1, 1).HasSpill Then Set rg = rg.Cells(1, 1).SpillingToRange
        End If
        ResolveToken = True
    End If
End Function

' A sheet-level name must keep its sheet, because the compiled formula may be
' evaluated somewhere else.
Private Function QualifiedName(ByVal nm As name) As String
    Dim s As String, p As Long
    s = nm.name
    If TypeName(nm.Parent) = "Worksheet" Then
        p = InStrRev(s, "!")
        QualifiedName = QuoteSheet(nm.Parent.name) & "!" & Mid$(s, p + 1)
    Else
        QualifiedName = s
    End If
End Function

Private Function CellKey(ByVal cell As Range) As String
    CellKey = cell.Worksheet.name & "!" & cell.Address
End Function

Private Function AbsRef(ByVal rg As Range) As String
    AbsRef = QuoteSheet(rg.Worksheet.name) & "!" & rg.Address
End Function

Private Function QuoteSheet(ByVal nm As String) As String
    QuoteSheet = "'" & Replace(nm, "'", "''") & "'"
End Function

Private Function Nice(ByVal rg As Range) As String
    Nice = rg.Worksheet.name & "!" & rg.Address(False, False)
End Function

Private Function LetName(ByVal cell As Range) As String
    Dim sn As String
    sn = cell.Worksheet.name
    If Not mSheetNo.Exists(sn) Then mSheetNo(sn) = mSheetNo.count + 1
    LetName = "s" & mSheetNo(sn) & "_" & Replace(cell.Address, "$", "")
End Function

' "_xlfn.FILTER" -> "FILTER"
Private Function BareFunction(ByVal s As String) As String
    Dim p As Long
    p = InStrRev(s, ".")
    If LCase$(Left$(s, 5)) = "_xlfn" Or LCase$(Left$(s, 5)) = "_xlws" Then s = Mid$(s, p + 1)
    BareFunction = UCase$(s)
End Function


' --- the tokenizer -------------------------------------------------------------
' Kinds: "t" text copied as is (operators, numbers, strings, array constants),
' "f" a function name (followed by "("), "r" a cell or range reference,
' "s" a structured reference, "n" a name, "x" a reference to another workbook.

Private Function Tokenize(ByVal f As String) As Collection
    Dim out As New Collection, i As Long, j As Long, n As Long, ch As String, w As String, nx As String
    If Left$(f, 1) = "=" Then f = Mid$(f, 2)
    n = Len(f)
    i = 1
    Do While i <= n
        ch = Mid$(f, i, 1)
        If ch = """" Then
            j = EndOfQuoted(f, i, """")
            out.Add Array("t", Mid$(f, i, j - i + 1))
            i = j + 1
        ElseIf ch = "{" Then
            j = i + 1
            Do While j <= n
                If Mid$(f, j, 1) = """" Then
                    j = EndOfQuoted(f, j, """") + 1
                ElseIf Mid$(f, j, 1) = "}" Then
                    Exit Do
                Else
                    j = j + 1
                End If
            Loop
            out.Add Array("t", Mid$(f, i, j - i + 1))
            i = j + 1
        ElseIf ch = "'" Then                          ' 'Sheet name'!A1
            j = EndOfQuoted(f, i, "'") + 1
            If InStr(Mid$(f, i, j - i), "[") > 0 Then
                If Mid$(f, j, 1) = "!" Then j = RefTail(f, j + 1)
                out.Add Array("x", Mid$(f, i, j - i))
            Else
                If Mid$(f, j, 1) = "!" Then j = RefTail(f, j + 1)
                out.Add Array("r", Mid$(f, i, j - i))
            End If
            i = j
        ElseIf ch = "[" Then                          ' [Book.xlsx]Sheet1!A1
            j = InStr(i, f, "]")
            If j = 0 Then j = n
            j = j + 1
            Do While j <= n
                If Not IsWordChar(Mid$(f, j, 1)) Then Exit Do
                j = j + 1
            Loop
            If Mid$(f, j, 1) = "!" Then j = RefTail(f, j + 1)
            out.Add Array("x", Mid$(f, i, j - i))
            i = j
        ElseIf IsWordStart(ch) Then
            j = i
            Do While j <= n
                If Not IsWordChar(Mid$(f, j, 1)) Then Exit Do
                j = j + 1
            Loop
            w = Mid$(f, i, j - i)
            nx = Mid$(f, j, 1)
            If nx = "!" Then
                j = RefTail(f, j + 1)
                out.Add Array("r", Mid$(f, i, j - i))
            ElseIf nx = "(" Then
                out.Add Array("f", w)
            ElseIf nx = "[" Then
                j = EndOfBrackets(f, j)
                out.Add Array("s", Mid$(f, i, j - i + 1))
                j = j + 1
            Else
                j = RefTail(f, i)
                w = Mid$(f, i, j - i)
                out.Add Array(IIf(LooksLikeRef(w), "r", "n"), w)
            End If
            i = j
        ElseIf ch Like "[0-9]" Then
            j = i
            Do While j <= n
                If Not (Mid$(f, j, 1) Like "[0-9]") Then Exit Do
                j = j + 1
            Loop
            If Mid$(f, j, 1) = ":" And (Mid$(f, j + 1, 1) Like "[0-9$]") Then    ' a row range, 3:5
                j = RefTail(f, i)
                out.Add Array("r", Mid$(f, i, j - i))
            Else
                Do While j <= n                         ' a number: 1.5, 2E-06
                    nx = Mid$(f, j, 1)
                    If nx Like "[0-9.]" Then
                        j = j + 1
                    ElseIf (nx = "E" Or nx = "e") And (Mid$(f, j + 1, 1) Like "[0-9+-]") Then
                        j = j + 2
                    Else
                        Exit Do
                    End If
                Loop
                out.Add Array("t", Mid$(f, i, j - i))
            End If
            i = j
        Else
            out.Add Array("t", ch)
            i = i + 1
        End If
    Loop
    Set Tokenize = out
End Function

' Position of the closing quote of a quoted run starting at i ("" or '' inside).
Private Function EndOfQuoted(ByVal f As String, ByVal i As Long, ByVal q As String) As Long
    Dim j As Long
    j = i + 1
    Do While j <= Len(f)
        If Mid$(f, j, 1) = q Then
            If Mid$(f, j + 1, 1) = q Then j = j + 2 Else Exit Do
        Else
            j = j + 1
        End If
    Loop
    EndOfQuoted = j
End Function

Private Function EndOfBrackets(ByVal f As String, ByVal i As Long) As Long
    Dim j As Long, depth As Long, ch As String
    For j = i To Len(f)
        ch = Mid$(f, j, 1)
        If ch = "'" Then
            j = j + 1                                   ' an escaped character in a column name
        ElseIf ch = "[" Then
            depth = depth + 1
        ElseIf ch = "]" Then
            depth = depth - 1
            If depth = 0 Then Exit For
        End If
    Next j
    EndOfBrackets = j
End Function

' After a reference starts at i: its characters, any ":part" and a final "#".
Private Function RefTail(ByVal f As String, ByVal i As Long) As Long
    Dim j As Long
    j = i
    Do
        Do While j <= Len(f)
            If Not IsWordChar(Mid$(f, j, 1)) Then Exit Do
            j = j + 1
        Loop
        If Mid$(f, j, 1) = ":" And (Mid$(f, j + 1, 1) Like "[A-Za-z0-9$]") Then
            j = j + 1
        Else
            Exit Do
        End If
    Loop
    If Mid$(f, j, 1) = "#" Then j = j + 1
    RefTail = j
End Function

Private Function IsWordStart(ByVal ch As String) As Boolean
    IsWordStart = (ch Like "[A-Za-z_$\]") Or (AscW(ch) And &HFFFF&) > 127
End Function

Private Function IsWordChar(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    IsWordChar = (ch Like "[A-Za-z0-9_.$\?]") Or (AscW(ch) And &HFFFF&) > 127
End Function

' A1, $A$1, A1:B5, A:A, 1:1, A1# - not a name.
Private Function LooksLikeRef(ByVal w As String) As Boolean
    Dim parts() As String, i As Long, p As String
    If Right$(w, 1) = "#" Then w = Left$(w, Len(w) - 1)
    parts = Split(w, ":")
    If UBound(parts) > 1 Then Exit Function
    For i = 0 To UBound(parts)
        p = Replace(parts(i), "$", "")
        If Not (IsCell(p) Or IsColumn(p) Or IsRowNum(p)) Then Exit Function
        If UBound(parts) = 0 And Not IsCell(p) Then Exit Function
    Next i
    LooksLikeRef = True
End Function

Private Function IsCell(ByVal p As String) As Boolean
    Dim i As Long
    i = 1
    Do While i <= Len(p) And Mid$(p, i, 1) Like "[A-Za-z]"
        i = i + 1
    Loop
    If i < 2 Or i > 4 Then Exit Function
    IsCell = IsRowNum(Mid$(p, i))
End Function

Private Function IsColumn(ByVal p As String) As Boolean
    IsColumn = (Len(p) >= 1 And Len(p) <= 3 And Not (p Like "*[!A-Za-z]*"))
End Function

Private Function IsRowNum(ByVal p As String) As Boolean
    IsRowNum = (Len(p) >= 1 And Len(p) <= 7 And Not (p Like "*[!0-9]*"))
End Function


' --- small helpers -------------------------------------------------------------

Private Sub Refuse(ByVal why As String)
    Err.Raise ERR_REFUSE, "modSolverCompile", why
End Sub

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
    NewDict.CompareMode = 1
End Function

Private Function StackColumn(ByVal items As Collection) As String
    If items.count = 1 Then StackColumn = items(1) Else StackColumn = "VSTACK(" & JoinCol(items, ",") & ")"
End Function

Private Function JoinCol(ByVal items As Collection, ByVal sep As String) As String
    Dim it As Variant, s As String, first As Boolean
    first = True
    For Each it In items
        s = s & IIf(first, "", sep) & it
        first = False
    Next it
    JoinCol = s
End Function

Private Function IsPlainNumber(ByVal s As String) As Boolean
    IsPlainNumber = (Len(s) > 0 And Not (s Like "*[!0-9.E+-]*"))
End Function

Private Function TF(ByVal b As Boolean) As String
    TF = IIf(b, "TRUE", "FALSE")
End Function

Private Function NumOr0(ByVal v As Variant) As Double
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then Exit Function
    NumOr0 = CDbl(v)
End Function

' A number as formula text, "." decimal whatever the locale.
Public Function Num(ByVal d As Double) As String
    Num = Trim$(Str$(d))
    If Left$(Num, 1) = "." Then Num = "0" & Num
    If Left$(Num, 2) = "-." Then Num = "-0" & Mid$(Num, 2)
End Function
