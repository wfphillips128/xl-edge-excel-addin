Attribute VB_Name = "modProblems"
Option Explicit
' Option Private Module: hides this module's procedures from other workbooks' code and from
' the Macros list. It does NOT stop a worksheet formula calling a Public Function (tested), so
' functions that read data or act also check modXLEdgeHelpers.FromCell().
Option Private Module

' ============================================================================
'  modProblems
'  Formula Problems: one list of the things that most often make a finance
'  workbook wrong without anyone noticing. Double-click a row to go to the cell.
'  (The idea comes from xlide_vbide's Problems panel, applied to formulas
'  instead of VBA.)
'
'  Rules (each can be switched off in the pane):
'    Error value        #REF!, #N/A, #DIV/0!, ... in any cell
'    Inconsistent       a formula that differs from the formulas on BOTH sides
'                       of it in its row, or above and below it in its column,
'                       when those neighbours agree with each other
'    Hard-coded number  a number typed inside a formula (=A1*1.05), other than
'                       the everyday ones in IGNORE_NUMBERS
'    External link      a formula that reads another workbook
'    Number as text     a typed value that looks like a number but is text
'
'  Speed: each sheet's used range is read ONCE into arrays (formulas in A1 and
'  R1C1 form, and values), and everything is checked in memory -- reading cell
'  by cell across 100,000 cells would take minutes, this takes a second or two.
'  Results stop at MAX_RESULTS so a broken workbook cannot freeze Excel.
' ============================================================================

Public Const RULE_ERRORS       As Long = 1
Public Const RULE_INCONSISTENT As Long = 2
Public Const RULE_HARDCODED    As Long = 4
Public Const RULE_EXTERNAL     As Long = 8
Public Const RULE_TEXTNUMBER   As Long = 16
Public Const RULE_ALL          As Long = 31

Public Const MAX_RESULTS As Long = 5000
Private Const IGNORE_NUMBERS As String = "|0|1|2|12|100|"   ' too common in formulas to be worth flagging

Private mCount As Long
Private mRows() As Variant          ' 1..MAX_RESULTS x 1..4: rule, sheet, address, detail
Private mTruncated As Boolean

' ----------------------------------------------------------------------------
'  Ribbon entry point
' ----------------------------------------------------------------------------
Public Sub UI_ShowFormulaProblems()
    If ActiveWorkbook Is Nothing Then
        MsgBox "Open a workbook first.", vbInformation, "Formula Problems"
        Exit Sub
    End If
    Dim f As frmProblems
    Set f = New frmProblems
    modModernUI.CenterOnExcel f
    f.Show vbModeless                       ' modeless: fix cells while the list stays open
End Sub

' ----------------------------------------------------------------------------
'  Scan
' ----------------------------------------------------------------------------
' Scans one sheet (sheetName <> "") or every worksheet of wb. Returns the number
' of problems found; read them with ResultRows / Truncated.
Public Function ScanWorkbook(ByVal wb As Workbook, ByVal sheetName As String, ByVal rules As Long) As Long
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    mCount = 0
    mTruncated = False
    ReDim mRows(1 To MAX_RESULTS, 1 To 4)

    Dim links As Variant, ws As Worksheet
    links = ExternalFileNames(wb)
    If Len(sheetName) > 0 Then
        ScanSheet wb.Worksheets(sheetName), rules, links
    Else
        For Each ws In wb.Worksheets
            If mTruncated Then Exit For
            ScanSheet ws, rules, links
        Next ws
    End If
    ScanWorkbook = mCount
End Function

Public Function ResultRows() As Variant
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    If mCount = 0 Then
        ResultRows = Empty
        Exit Function
    End If
    Dim out() As Variant, i As Long, j As Long
    ReDim out(1 To mCount, 1 To 4)
    For i = 1 To mCount
        For j = 1 To 4
            out(i, j) = mRows(i, j)
        Next j
    Next i
    ResultRows = out
End Function

Public Function Truncated() As Boolean
    Truncated = mTruncated
End Function

Private Sub ScanSheet(ByVal ws As Worksheet, ByVal rules As Long, ByVal links As Variant)
    Dim used As Range
    Set used = ws.UsedRange
    If used.Cells.CountLarge = 1 And IsEmpty(used.Value2) Then Exit Sub

    Dim fA1 As Variant, fR1C1 As Variant, v As Variant
    fA1 = AsGrid(used.Formula)
    fR1C1 = AsGrid(used.FormulaR1C1)
    v = AsGrid(used.Value2)

    Dim r0 As Long, c0 As Long, nr As Long, nc As Long, i As Long, j As Long
    r0 = used.row: c0 = used.Column
    nr = UBound(fA1, 1): nc = UBound(fA1, 2)
    Dim label As String
    label = ws.name & IIf(ws.Visible <> xlSheetVisible, " (hidden)", "")

    Dim f As String, isF As Boolean, hit As String
    For i = 1 To nr
        For j = 1 To nc
            If mTruncated Then Exit Sub
            f = CStr(fA1(i, j))
            isF = (Left$(f, 1) = "=")

            If (rules And RULE_ERRORS) Then
                If IsError(v(i, j)) Then Add "Error value", label, r0 + i - 1, c0 + j - 1, ErrorText(v(i, j)) & IIf(isF, "   " & f, "")
            End If
            If isF Then
                If (rules And RULE_INCONSISTENT) Then
                    hit = Inconsistency(fR1C1, i, j, nr, nc)
                    If Len(hit) > 0 Then Add "Inconsistent", label, r0 + i - 1, c0 + j - 1, hit & "   " & f
                End If
                If (rules And RULE_HARDCODED) Then
                    hit = HardCodedNumbers(f)
                    If Len(hit) > 0 Then Add "Hard-coded number", label, r0 + i - 1, c0 + j - 1, hit & "   " & f
                End If
                If (rules And RULE_EXTERNAL) Then
                    hit = ExternalReference(f, links)
                    If Len(hit) > 0 Then Add "External link", label, r0 + i - 1, c0 + j - 1, hit & "   " & f
                End If
            ElseIf (rules And RULE_TEXTNUMBER) Then
                If VarType(v(i, j)) = vbString Then
                    If LooksNumeric(CStr(v(i, j))) Then Add "Number as text", label, r0 + i - 1, c0 + j - 1, """" & v(i, j) & """"
                End If
            End If
        Next j
    Next i
End Sub

Private Sub Add(ByVal rule As String, ByVal sheet As String, ByVal row As Long, ByVal col As Long, ByVal detail As String)
    If mCount >= MAX_RESULTS Then
        mTruncated = True
        Exit Sub
    End If
    mCount = mCount + 1
    mRows(mCount, 1) = rule
    mRows(mCount, 2) = sheet
    mRows(mCount, 3) = ColumnLetters(col) & row
    mRows(mCount, 4) = Left$(detail, 250)
End Sub

' ----------------------------------------------------------------------------
'  Rules
' ----------------------------------------------------------------------------
' Differs from both neighbours in the row (which agree with each other), or
' from both neighbours in the column. R1C1 form makes "the same formula" mean
' the same thing in every cell: =A1*2 in B1 and =A2*2 in B2 are both =RC[-1]*2.
' ByRef on purpose: ByVal would copy the whole sheet's formula array on every
' call (measured: 20 seconds for 20,000 cells instead of a fraction of one).
Private Function Inconsistency(ByRef g As Variant, ByVal i As Long, ByVal j As Long, _
                               ByVal nr As Long, ByVal nc As Long) As String
    Dim me_ As String
    me_ = CStr(g(i, j))
    If j > 1 And j < nc Then
        If IsFormulaText(g(i, j - 1)) And CStr(g(i, j - 1)) = CStr(g(i, j + 1)) And CStr(g(i, j - 1)) <> me_ Then
            Inconsistency = "differs from the formulas left and right of it"
            Exit Function
        End If
    End If
    If i > 1 And i < nr Then
        If IsFormulaText(g(i - 1, j)) And CStr(g(i - 1, j)) = CStr(g(i + 1, j)) And CStr(g(i - 1, j)) <> me_ Then
            Inconsistency = "differs from the formulas above and below it"
        End If
    End If
End Function

' Numbers typed into a formula, outside strings and outside cell references.
' Returns them, comma-separated ("" when there are none worth flagging).
Public Function HardCodedNumbers(ByVal f As String) As String
    Dim i As Long, n As Long, ch As String, prev As String, tok As String, out As String
    n = Len(f)
    i = 2                                   ' skip the "="
    Do While i <= n
        ch = Mid$(f, i, 1)
        If ch = """" Then                   ' "string literal" ("" inside is an escaped quote)
            i = i + 1
            Do While i <= n
                If Mid$(f, i, 1) = """" Then
                    If Mid$(f, i + 1, 1) = """" Then i = i + 1 Else Exit Do
                End If
                i = i + 1
            Loop
            i = i + 1
        ElseIf ch = "'" Then                ' 'quoted sheet name'!
            i = InStr(i + 1, f, "'")
            If i = 0 Then Exit Do
            i = i + 1
        ElseIf ch = "[" Then                ' [external book] or table[column]
            i = InStr(i + 1, f, "]")
            If i = 0 Then Exit Do
            i = i + 1
        ElseIf ch Like "[0-9]" Or (ch = "." And Mid$(f, i + 1, 1) Like "[0-9]") Then
            prev = IIf(i > 2, Mid$(f, i - 1, 1), "=")
            tok = ""
            Do While i <= n
                ch = Mid$(f, i, 1)
                If ch Like "[0-9.]" Or ((ch = "E" Or ch = "e") And Mid$(f, i + 1, 1) Like "[0-9+-]") Then
                    tok = tok & ch
                    If ch = "E" Or ch = "e" Then i = i + 1: tok = tok & Mid$(f, i, 1)
                    i = i + 1
                Else
                    Exit Do
                End If
            Loop
            ' A number glued to a letter, $ or ! is part of a reference (A1, $B$3, Sheet2!C4);
            ' one followed by ":" or a letter is a row/column range (1:1) or a name.
            If Not (prev Like "[A-Za-z$!_]") And Not (Mid$(f, i, 1) Like "[A-Za-z:!_(]") Then
                If Not IsEverydayNumber(tok) Then
                    If InStr("," & out & ",", "," & tok & ",") = 0 Then out = out & IIf(Len(out) > 0, ", ", "") & tok
                End If
            End If
        ElseIf ch Like "[A-Za-z_]" Then     ' a name or function: skip the whole word (e.g. LOG10)
            Do While i <= n
                If Not (Mid$(f, i, 1) Like "[A-Za-z0-9_.]") Then Exit Do
                i = i + 1
            Loop
        Else
            i = i + 1
        End If
    Loop
    HardCodedNumbers = out
End Function

' Numbers too common in formulas to be worth flagging (shared with Workbook Analysis).
Public Function IsEverydayNumber(ByVal tok As String) As Boolean
    IsEverydayNumber = (InStr(IGNORE_NUMBERS, "|" & tok & "|") > 0)
End Function

' A formula that reads another workbook. Uses Excel's own list of linked files,
' so a structured reference like Table1[Column] is never mistaken for one.
Private Function ExternalReference(ByVal f As String, ByVal links As Variant) As String
    If Not IsArray(links) Then Exit Function
    Dim k As Long, nm As String
    For k = LBound(links) To UBound(links)
        nm = Mid$(links(k), InStrRev(links(k), "\") + 1)
        If InStr(1, f, "[" & nm & "]", vbTextCompare) > 0 Or InStr(1, f, links(k), vbTextCompare) > 0 Then
            ExternalReference = "reads " & nm
            Exit Function
        End If
    Next k
End Function

Private Function ExternalFileNames(ByVal wb As Workbook) As Variant
    On Error Resume Next
    ExternalFileNames = wb.LinkSources(xlExcelLinks)          ' Empty when there are none
End Function

Public Function LooksNumeric(ByVal s As String) As Boolean
    Dim t As String
    t = Trim$(s)
    If Len(t) = 0 Or Len(t) > 30 Then Exit Function
    t = Replace(Replace(Replace(t, ",", ""), "$", ""), "%", "")
    If Left$(t, 1) = "(" And Right$(t, 1) = ")" Then t = "-" & Mid$(t, 2, Len(t) - 2)   ' (1,234) accounting negative
    If Not (t Like "*[0-9]*") Then Exit Function
    If t Like "*[!0-9.+-]*" Then Exit Function
    LooksNumeric = IsNumeric(t)
End Function

' ----------------------------------------------------------------------------
'  Helpers
' ----------------------------------------------------------------------------
Private Function AsGrid(ByVal x As Variant) As Variant
    If IsArray(x) Then
        AsGrid = x
    Else
        Dim g(1 To 1, 1 To 1) As Variant
        g(1, 1) = x
        AsGrid = g
    End If
End Function

Private Function IsFormulaText(ByVal x As Variant) As Boolean
    If VarType(x) = vbString Then IsFormulaText = (Left$(x, 1) = "=")
End Function

' An Excel error value cannot be converted with CLng (Type mismatch); it can be
' compared with CVErr(code).
Public Function ErrorText(ByVal e As Variant) As String
    Dim codes As Variant, names As Variant, k As Long
    codes = Array(2007, 2042, 2029, 2000, 2036, 2023, 2015, 2045, 2047, 2043, 2046, 2048, 2049, 2050)
    names = Array("#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!", "#SPILL!", _
                  "#BLOCKED!", "#GETTING_DATA", "#CONNECT!", "#UNKNOWN!", "#FIELD!", "#CALC!")
    For k = LBound(codes) To UBound(codes)
        If e = CVErr(codes(k)) Then
            ErrorText = names(k)
            Exit Function
        End If
    Next k
    ErrorText = "error value"
End Function

Public Function ColumnLetters(ByVal c As Long) As String
    Dim s As String
    Do While c > 0
        s = Chr$(65 + (c - 1) Mod 26) & s
        c = (c - 1) \ 26
    Loop
    ColumnLetters = s
End Function
