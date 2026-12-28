Attribute VB_Name = "modSolverLib"
' =============================================================================
' modSolverLib - the Solver LAMBDA library, bundled in the add-in. No user
' interface: drivable from the Immediate window.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' WHERE THE FUNCTIONS COME FROM. A copy of the Solver LAMBDA library (the public
' gist SOLVER_GIST_URL) is bundled on the very-hidden sheet shtSolverLib, pinned
' to SOLVER_LIBRARY_VERSION. tools\solver_bundle.py writes that sheet from the
' gist file, so the VBA and the LAMBDAs can never be out of step. No network.
'
' TWO WAYS THE LIBRARY IS USED
'   1. A solve run by the LAMBDA Solver dialog. The functions it needs are
'      defined for the length of the solve and removed straight after
'      (InstallTemporary / RemoveTemporary): in THIS ADD-IN for Simplex LP, in
'      the user's workbook for the other methods (their compiled formula may
'      call the user's own named functions, which only exist there).
'   2. A live formula written into the user's workbook. Then
'      SolverEnsureFunctions installs only the functions that formula calls, plus
'      everything those call, and stamps the version, as Monte Carlo does.
'
' THE LAMBDA CHARACTER. Every name ends in U+03BB. A .bas file is Windows-1252,
' which has no such character, so it is built with ChrW and never written here.
' =============================================================================
Option Explicit
Option Private Module

Public Const SOLVER_LIBRARY_VERSION As String = "0.9.2"
Public Const SOLVER_GIST_URL As String = "https://gist.github.com/wfphillips128/ba5673a3b89861d6f6e991e145d59d87"
Public Const SOLVER_VERSION_NAME As String = "Solver_LibraryVersion"

Private Const BUNDLE_SHEET As String = "shtSolverLib"
Private Const BUNDLE_VERSION_CELL As String = "F1"

Private mBundle As Object               ' name -> Array(name, formula, description)
Private mBundleOrder As Collection      ' names, in library order


' U+03BB GREEK SMALL LETTER LAMBDA.
Public Function SolverLam() As String
    SolverLam = ChrW$(&H3BB)
End Function

' "fx.SolveLP" -> the full library name, with the lambda on the end.
Public Function SolverName(ByVal baseName As String) As String
    If Right$(baseName, 1) = SolverLam() Then SolverName = baseName Else SolverName = baseName & SolverLam()
End Function

' True when the bundle is present and matches SOLVER_LIBRARY_VERSION; otherwise
' why says what is wrong.
Public Function SolverBundleReady(Optional ByRef why As String) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    LoadBundle why
    SolverBundleReady = (Len(why) = 0)
End Function

Public Function SolverBundleCount() As Long
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim why As String
    LoadBundle why
    If Len(why) = 0 Then SolverBundleCount = mBundleOrder.count
End Function

' Read the bundle sheet once per session.
Private Sub LoadBundle(ByRef why As String)
    Dim ws As Worksheet, data As Variant, n As Long, i As Long, nm As String, ver As String
    why = ""
    If Not mBundle Is Nothing Then Exit Sub

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BUNDLE_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        why = "The Solver LAMBDA library is not bundled in this copy of XL Edge " & _
              "(the sheet " & BUNDLE_SHEET & " is missing)."
        Exit Sub
    End If
    ver = CStr(ws.Range(BUNDLE_VERSION_CELL).Value2)
    If ver <> SOLVER_LIBRARY_VERSION Then
        why = "The Solver LAMBDA library bundled in XL Edge is version " & ver & _
              ", but this version of XL Edge needs " & SOLVER_LIBRARY_VERSION & "."
        Exit Sub
    End If
    n = ws.Cells(ws.rows.count, 1).End(xlUp).Row - 1
    If n < 1 Then
        why = "The Solver LAMBDA library bundled in XL Edge is empty."
        Exit Sub
    End If

    data = ws.Range("A2").Resize(n, 3).Value2
    Set mBundle = CreateObject("Scripting.Dictionary")
    mBundle.CompareMode = 1                          ' vbTextCompare, as Excel names are
    Set mBundleOrder = New Collection
    For i = 1 To n
        nm = Trim$(CStr(data(i, 1)))
        If Len(nm) > 0 Then
            mBundle(nm) = Array(nm, CStr(data(i, 2)), CStr(data(i, 3)))
            mBundleOrder.Add nm
        End If
    Next i
End Sub

' Every fx.Something<lambda> name a formula mentions. The lambda at the end is
' what makes a plain text scan reliable. A name mentioned only in a comment
' costs one extra install, nothing more.
Private Function ReferencedNames(ByVal formula As String) As Collection
    Dim out As New Collection, seen As Object
    Dim p As Long, q As Long, tok As String
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = 1
    p = InStr(1, formula, "fx.", vbTextCompare)
    Do While p > 0
        q = InStr(p, formula, SolverLam())
        If q = 0 Then Exit Do
        tok = Mid$(formula, p, q - p + 1)
        If IsPlainWord(Mid$(tok, 4, Len(tok) - 4)) Then
            If Not seen.Exists(tok) Then
                seen(tok) = True
                out.Add tok
            End If
        End If
        p = InStr(p + 1, formula, "fx.", vbTextCompare)
    Loop
    Set ReferencedNames = out
End Function

Private Function IsPlainWord(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Not (Mid$(s, i, 1) Like "[A-Za-z0-9]") Then Exit Function
    Next i
    IsPlainWord = True
End Function

' The given functions plus everything they call, directly or not, as bundle
' entries Array(name, formula, description) in library order. names: an Array
' or Collection of base names ("fx.SolveLP") or full names.
Public Function SolverDependencyClosure(ByVal names As Variant) As Collection
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim out As New Collection, want As Object, stack As New Collection
    Dim nm As Variant, dep As Variant, why As String, key As String

    Set SolverDependencyClosure = out
    LoadBundle why
    If Len(why) > 0 Then Exit Function

    Set want = CreateObject("Scripting.Dictionary")
    want.CompareMode = 1
    For Each nm In names
        stack.Add SolverName(CStr(nm))
    Next nm
    Do While stack.count > 0
        key = stack(stack.count)
        stack.Remove stack.count
        If Not want.Exists(key) And mBundle.Exists(key) Then
            want(key) = True
            For Each dep In ReferencedNames(CStr(mBundle(key)(1)))
                stack.Add CStr(dep)
            Next dep
        End If
    Loop
    For Each nm In mBundleOrder
        If want.Exists(nm) Then out.Add mBundle(nm)
    Next nm
End Function

Private Function HasName(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim s As String
    If wb Is Nothing Then Exit Function
    On Error Resume Next
    s = wb.names(nm).RefersTo
    On Error GoTo 0
    HasName = (Len(s) > 0)
End Function

' The library version stamped in a workbook, or "" if none.
Public Function SolverWorkbookVersion(ByVal wb As Workbook) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim s As String
    On Error Resume Next
    s = wb.names(SOLVER_VERSION_NAME).RefersTo
    On Error GoTo 0
    SolverWorkbookVersion = Trim$(Replace(Replace(s, "=", ""), """", ""))
End Function

' The library's names already defined in a workbook (fx.Solve..., fx.GoalSeek).
Private Function InstalledNames(ByVal wb As Workbook) As Collection
    Dim out As New Collection, nm As name, s As String, why As String
    LoadBundle why
    Set InstalledNames = out
    If Len(why) > 0 Then Exit Function
    For Each nm In wb.names
        s = nm.name
        If mBundle.Exists(s) Then out.Add s
    Next nm
End Function

' For a live formula in the user's workbook: make sure wb can
' evaluate the named functions. Same version: install what is missing. Older or
' unstamped: refresh every library name already there too, so the workbook
' never mixes versions. added counts the names written; why explains a False.
Public Function SolverEnsureFunctions(ByVal wb As Workbook, ByVal names As Variant, _
                                     ByRef added As Long, ByRef fromVersion As String, _
                                     Optional ByRef why As String) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim installed As Collection, todo As New Collection, Failed As New Collection
    Dim both As New Collection, e As Variant, nm As Variant, cur As String

    added = 0
    fromVersion = ""
    why = ""
    If wb Is Nothing Then Exit Function
    If Not SolverBundleReady(why) Then Exit Function

    Set installed = InstalledNames(wb)
    cur = SolverWorkbookVersion(wb)
    If installed.count > 0 And cur <> SOLVER_LIBRARY_VERSION Then
        fromVersion = IIf(Len(cur) > 0, cur, "an earlier version")
        For Each nm In names
            both.Add nm
        Next nm
        For Each nm In installed
            both.Add nm
        Next nm
        Set todo = SolverDependencyClosure(both)
    Else
        For Each e In SolverDependencyClosure(names)
            If Not HasName(wb, CStr(e(0))) Then todo.Add e
        Next e
    End If

    If todo.count > 0 Then added = modLambdaLib.AddEntriesToWorkbook(todo, wb, Failed)

    If SolverDependencyClosure(names).count = 0 Then
        why = "None of the requested functions are in the bundled Solver library."
        Exit Function
    End If
    For Each e In SolverDependencyClosure(names)
        If Not HasName(wb, CStr(e(0))) Then
            why = CStr(e(0)) & " could not be added to the workbook."
            If Failed.count > 0 Then why = why & vbCrLf & vbCrLf & "Excel said: " & CStr(Failed(1))
            Exit Function
        End If
    Next e

    If cur <> SOLVER_LIBRARY_VERSION Then
        On Error Resume Next
        wb.names(SOLVER_VERSION_NAME).Delete
        On Error GoTo 0
        wb.names.Add name:=SOLVER_VERSION_NAME, RefersTo:="=""" & SOLVER_LIBRARY_VERSION & """", Visible:=False
    End If
    SolverEnsureFunctions = True
End Function

' For a solve run by the dialog: define the functions (and what they call) in
' wb for the length of the solve, so a formula there can call them. Only names
' wb does not already have are added. Returns the names written, for
' RemoveTemporary; Nothing (with why) if any could not be added.
' The caller MUST call RemoveTemporary afterwards, error or not.
Public Function InstallTemporary(ByVal wb As Workbook, ByVal names As Variant, ByRef why As String) As Collection
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim closure As Collection, todo As New Collection, Failed As New Collection, done As New Collection, e As Variant
    why = ""
    If Not SolverBundleReady(why) Then Exit Function
    Set closure = SolverDependencyClosure(names)
    If closure.count = 0 Then
        why = "None of the requested functions are in the bundled Solver library."
        Exit Function
    End If
    For Each e In closure
        If Not HasName(wb, CStr(e(0))) Then todo.Add e
    Next e
    If todo.count > 0 Then modLambdaLib.AddEntriesToWorkbook todo, wb, Failed
    For Each e In todo
        If HasName(wb, CStr(e(0))) Then done.Add CStr(e(0))
    Next e
    If done.count < todo.count Then
        why = "The Solver functions could not be loaded."
        If Failed.count > 0 Then why = why & vbCrLf & vbCrLf & "Excel said: " & CStr(Failed(1))
        RemoveTemporary wb, done
        Exit Function
    End If
    Set InstallTemporary = done
End Function

Public Sub RemoveTemporary(ByVal wb As Workbook, ByVal added As Collection)
    Dim nm As Variant
    If added Is Nothing Or wb Is Nothing Then Exit Sub
    On Error Resume Next
    For Each nm In added
        wb.names(CStr(nm)).Delete
    Next nm
    On Error GoTo 0
    ' Excel also adds hidden "_xlfn.FILTER" / "_xlpm.x" / "_xlop.x" names while a LAMBDA
    ' that uses them is defined. They cannot be deleted from code, and Excel
    ' drops them by itself when the file is saved (tested 2026-12-10).
End Sub

' The hidden sheet the dialog's solves calculate on (columns H onward; A:F hold
' the bundle).
Public Function SolverScratchSheet() As Worksheet
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Set SolverScratchSheet = ThisWorkbook.Worksheets(BUNDLE_SHEET)
End Function
