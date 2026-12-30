Attribute VB_Name = "modAnalysisParse"
Option Explicit
Option Private Module

' ============================================================================
'  modAnalysisParse
'  Reads one formula for Workbook Analysis: which cells it uses, and which
'  constants, IFs and errors are typed inside it.
'
'  WHY R1C1. In R1C1 form a formula that was filled down reads the same in every
'  row (=RC[-1]*2), so each distinct text is read ONCE however many cells hold
'  it. The references are kept as offsets and turned into real addresses per cell.
'  It also removes a classic trap: in A1 form "LOG10" looks like a cell.
' ============================================================================

Public Const REF_RANGE As Long = 1
Public Const REF_NAME As Long = 2
Public Const REF_TABLE As Long = 3
Public Const REF_SPILL As Long = 4

Public Const PART_BODY As Long = 0          ' parts of a table a reference can mean
Public Const PART_ALL As Long = 1
Public Const PART_THISROW As Long = 2
Public Const PART_HEADERS As Long = 3
Public Const PART_TOTALS As Long = 4

Private Const MAX_ROW As Long = 1048576
Private Const MAX_COL As Long = 16384

Private Const FN_IF As Long = 1             ' the functions whose brackets the parser must recognize
Private Const FN_LET As Long = 2
Private Const FN_LAMBDA As Long = 3

Public Type TRef
    kind As Long
    sheetA As Long                          ' 0 = the formula's own sheet
    sheetB As Long                          ' differs from sheetA only for Sheet1:Sheet3!A1
    r1 As Long: c1 As Long: r2 As Long: c2 As Long
    r1Rel As Boolean: c1Rel As Boolean: r2Rel As Boolean: c2Rel As Boolean
    whole As Boolean                        ' a whole column or row, e.g. A:A
    item As Long                            ' REF_NAME / REF_TABLE: which one
    part As Long
    isCall As Boolean                       ' a LAMBDA name used as a function
End Type

Public Type TParsed
    refs() As TRef
    nRefs As Long
    hasRef As Boolean                       ' a cell, name or table (not a LAMBDA call)
    hasNumber As Boolean
    unusual As String                       ' numbers beyond the everyday ones, comma-separated
    hasText As Boolean
    ifDepth As Long
    external As String                      ' the other workbook, "" if none
    errorText As Boolean                    ' #REF!, #N/A ... typed in the formula itself
    sign As String                          ' "+", "-" or ""
End Type

' Look-up lists, filled by modWorkbookAnalysis before the first formula is read.
Private mSheets As Collection               ' "k" & lower-case sheet name -> index
Private mNames As Collection                ' "scope!name" -> index (scope 0 = whole workbook)
Private mTables As Collection
Private mColumns As Collection              ' "table|column" -> position in the table

' LET and LAMBDA variables of the formula being read. A variable hides a workbook name with the
' same spelling, but only inside its own brackets, so each is kept with the bracket depth it belongs to.
Private Type TVar
    name As String                          ' lower case
    depth As Long
    live As Boolean                         ' a LET variable starts after its own value: LET(tax, tax*2, ...)
End Type
Private mVars() As TVar
Private mVarCount As Long

Public Sub ResetLookups()
    Set mSheets = New Collection
    Set mNames = New Collection
    Set mTables = New Collection
    Set mColumns = New Collection
End Sub

Public Sub ReleaseLookups()
    Set mSheets = Nothing: Set mNames = Nothing: Set mTables = Nothing: Set mColumns = Nothing
End Sub

Public Sub RegisterSheet(ByVal nm As String, ByVal idx As Long)
    AddKey mSheets, "k" & nm, idx
End Sub
Public Sub RegisterName(ByVal nm As String, ByVal scope As Long, ByVal idx As Long)
    AddKey mNames, scope & "!" & nm, idx
End Sub
Public Sub RegisterTable(ByVal nm As String, ByVal idx As Long)
    AddKey mTables, "k" & nm, idx
End Sub
Public Sub RegisterColumn(ByVal tableIdx As Long, ByVal nm As String, ByVal pos As Long)
    AddKey mColumns, tableIdx & "|" & nm, pos
End Sub

Private Sub AddKey(ByVal c As Collection, ByVal key As String, ByVal idx As Long)
    On Error Resume Next                    ' a second entry with the same key is ignored
    c.Add idx, key
End Sub

' 0 when absent. (A Collection has no "exists" test; asking and catching the error is the test.)
Private Function Lookup(ByVal c As Collection, ByVal key As String) As Long
    On Error Resume Next
    Lookup = c.item(key)
End Function

' ----------------------------------------------------------------------------
'  f: the formula in R1C1 form.  ownSheet: index of the sheet it is on.
'  ownTable: the table its cell is in (for [@Column] with no table name), or 0.
' ----------------------------------------------------------------------------
Public Sub ParseFormula(ByVal f As String, ByVal ownSheet As Long, ByVal ownTable As Long, ByRef p As TParsed)
    Dim i As Long, n As Long, ch As String, w As String, k As Long, j As Long
    Dim stackFn() As Long, stackArg() As Long, depth As Long, ifNow As Long, inBraces As Boolean
    Dim shA As Long, shB As Long, qualified As Boolean, isSpan As Boolean, r As TRef, blank As TRef

    p.nRefs = 0
    ReDim p.refs(1 To 4)
    p.hasRef = False: p.hasNumber = False: p.unusual = "": p.hasText = False
    p.ifDepth = 0: p.external = "": p.errorText = False: p.sign = ""
    ReDim stackFn(0 To 16)                                  ' per open bracket: which function, which argument
    ReDim stackArg(0 To 16)
    ReDim mVars(1 To 8)
    mVarCount = 0
    n = Len(f)
    ch = Mid$(f, 2, 1)
    If ch = "+" Or ch = "-" Then p.sign = ch

    i = 2
    Do While i <= n
        ch = Mid$(f, i, 1)
        Select Case True

        Case ch = """"                                      ' "text"
            i = SkipQuoted(f, i, """")
            p.hasText = True

        Case ch = "'"                                       ' 'sheet name'!
            j = SkipQuoted(f, i, "'")
            w = Replace(Mid$(f, i + 1, j - i - 2), "''", "'")
            i = j
            If Mid$(f, i, 1) = "!" Then
                i = i + 1
                SetSheet w, p, shA, shB
                qualified = True
                GoTo NextToken
            End If

        Case ch = "["                                       ' [Book]Sheet!  or  [@Column]
            j = SkipBrackets(f, i)
            k = j
            Do While k <= n
                If Not IsWordChar(Mid$(f, k, 1)) Then Exit Do
                k = k + 1
            Loop
            If k > j And Mid$(f, k, 1) = "!" Then
                SetSheet Mid$(f, i, k - i), p, shA, shB
                qualified = True
                i = k + 1
                GoTo NextToken
            End If
            If stackFn(depth) = FN_LAMBDA And NextChar(f, j) = "," Then
                AddVar Mid$(f, i + 1, j - i - 2), depth, True       ' LAMBDA(x, [optional], ...)
            ElseIf ownTable > 0 Then
                AddTableRef p, ownTable, Mid$(f, i + 1, j - i - 2)
            End If
            i = j

        Case ch = "#"                                       ' an error typed in the formula
            p.errorText = True
            j = i + 1
            Do While j <= n
                If Not (Mid$(f, j, 1) Like "[A-Za-z0-9/_]") Then Exit Do
                j = j + 1
            Loop
            If Mid$(f, j, 1) = "!" Or Mid$(f, j, 1) = "?" Then j = j + 1
            If UCase$(Mid$(f, i, 5)) = "#REF!" Then p.hasRef = True
            i = j

        Case ch = "." And Mid$(f, i - 1, 1) = ":"           ' trim reference to something other than a cell
            i = i + 1

        Case ch Like "[0-9]" Or (ch = "." And Mid$(f, i + 1, 1) Like "[0-9]")
            j = i
            Do While j <= n
                ch = Mid$(f, j, 1)
                If ch Like "[0-9.]" Then
                    j = j + 1
                ElseIf (ch = "E" Or ch = "e") And Mid$(f, j + 1, 1) Like "[0-9+-]" Then
                    j = j + 2
                Else
                    Exit Do
                End If
            Loop
            w = Mid$(f, i, j - i)
            If IsWordChar(Mid$(f, j, 1)) Then               ' a bare sheet name that starts with a digit
                Do While j <= n
                    If Not IsWordChar(Mid$(f, j, 1)) Then Exit Do
                    j = j + 1
                Loop
                If Mid$(f, j, 1) = "!" Then
                    SetSheet Mid$(f, i, j - i), p, shA, shB
                    qualified = True
                    i = j + 1
                    GoTo NextToken
                End If
            Else
                p.hasNumber = True
                If Not modProblems.IsEverydayNumber(w) Then
                    If InStr(", " & p.unusual & ",", ", " & w & ",") = 0 Then
                        p.unusual = p.unusual & IIf(Len(p.unusual) > 0, ", ", "") & w
                    End If
                End If
            End If
            i = j

        Case ch = "("
            depth = depth + 1
            If depth > UBound(stackFn) Then
                ReDim Preserve stackFn(0 To depth * 2)
                ReDim Preserve stackArg(0 To depth * 2)
            End If
            stackFn(depth) = 0: stackArg(depth) = 1
            i = i + 1

        Case ch = ")"
            If depth > 0 Then
                If stackFn(depth) = FN_IF Then ifNow = ifNow - 1
                DropVars depth
                depth = depth - 1
            End If
            i = i + 1

        Case ch = "{" Or ch = "}"                           ' {1,2,3}: these commas do not separate arguments
            inBraces = (ch = "{")
            i = i + 1

        Case ch = ","
            If Not inBraces Then
                stackArg(depth) = stackArg(depth) + 1
                ' LET(name, value, name, value, ..., result): after a value, its name can be used.
                If stackFn(depth) = FN_LET And stackArg(depth) Mod 2 = 1 Then StartVars depth
            End If
            i = i + 1

        Case IsWordChar(ch)
            r = blank
            j = ReadCell(f, i, r)
            ' A bare R or C would be the formula's own row or column, which it cannot use without
            ' going round in circles. In practice it is a variable: LAMBDA(c, AVERAGE(c)).
            If j = i + 1 And Not qualified Then
                If Mid$(f, TrimDot(f, j), 1) <> ":" Then j = 0      ' nested: VBA always evaluates both sides of And
            End If
            If j > 0 Then                                   ' a cell, range or spilled range
                r.sheetA = shA: r.sheetB = shB
                If Mid$(f, j, 1) = "#" And Not r.whole Then
                    r.kind = REF_SPILL
                    j = j + 1
                Else
                    r.kind = REF_RANGE
                    j = TrimDot(f, j)                       ' A1:.A9, A1.:A9, A1.:.A9 mean A1:A9 without its blank ends
                    If Mid$(f, j, 1) = ":" Then
                        Dim q As TRef
                        q = blank
                        k = j + 1
                        If Mid$(f, k, 1) = "." Then k = k + 1
                        k = ReadCell(f, k, q)
                        If k > 0 Then
                            r.r2 = q.r2: r.r2Rel = q.r2Rel: r.c2 = q.c2: r.c2Rel = q.c2Rel
                            j = k
                        End If
                    End If
                End If
                ' A reference into another workbook has no sheet here: noted as external only.
                p.hasRef = True
                If shA >= 0 Then PushRef p, r
                i = j
            Else
                j = i
                Do While j <= n
                    If Not IsWordChar(Mid$(f, j, 1)) Then Exit Do
                    j = j + 1
                Loop
                w = Mid$(f, i, j - i)
                ch = Mid$(f, j, 1)
                If ch = ":" And Len(w) > 1 And Right$(w, 1) = "." Then w = Left$(w, Len(w) - 1)     ' Rate.:B9
                isSpan = False                              ' asked on its own: SheetSpan changes w, and VBA
                If ch = ":" And Not qualified Then isSpan = SheetSpan(f, j, w, k)    ' would call it inside any And
                If ch = "!" Then                            ' Sheet1!
                    SetSheet w, p, shA, shB
                    qualified = True
                    i = j + 1
                    GoTo NextToken
                ElseIf isSpan Then                          ' Sheet1:Sheet3!
                    SetSheet w, p, shA, shB
                    qualified = True
                    i = k
                    GoTo NextToken
                ElseIf ch = "(" Then
                    depth = depth + 1
                    If depth > UBound(stackFn) Then
                        ReDim Preserve stackFn(0 To depth * 2)
                        ReDim Preserve stackArg(0 To depth * 2)
                    End If
                    stackArg(depth) = 1
                    Select Case UCase$(w)
                        Case "IF": stackFn(depth) = FN_IF
                        Case "LET": stackFn(depth) = FN_LET
                        Case "LAMBDA": stackFn(depth) = FN_LAMBDA
                        Case Else: stackFn(depth) = 0
                    End Select
                    If stackFn(depth) = FN_IF Then
                        ifNow = ifNow + 1
                        If ifNow > p.ifDepth Then p.ifDepth = ifNow
                    ElseIf Not IsVar(w) Then                ' a variable can hold a LAMBDA: LET(f, LAMBDA(...), f(1))
                        k = FindName(w, ownSheet, shA)
                        If k > 0 Then AddNameRef p, k, True
                    End If
                    i = j + 1
                ElseIf ch = "[" Then                        ' Table1[...]
                    k = Lookup(mTables, "k" & w)
                    i = j
                    j = SkipBrackets(f, i)
                    p.hasRef = True
                    If k > 0 Then AddTableRef p, k, Mid$(f, i + 1, j - i - 2)
                    i = j
                ElseIf Not qualified And Declares(stackFn(depth), stackArg(depth), NextChar(f, j)) Then
                    AddVar w, depth, (stackFn(depth) = FN_LAMBDA)
                    i = j
                ElseIf Not qualified And IsVar(w) Then      ' a variable, even if a name has the same spelling
                    i = j
                Else
                    If UCase$(w) <> "TRUE" And UCase$(w) <> "FALSE" Then
                        k = FindName(w, ownSheet, shA)
                        If k > 0 Then
                            p.hasRef = True
                            AddNameRef p, k, False
                        Else
                            k = Lookup(mTables, "k" & w)
                            If k > 0 Then AddTableRef p, k, ""
                            If shA < 0 Then p.hasRef = True ' a name in another workbook
                        End If                              ' otherwise: a LET or LAMBDA variable
                    End If
                    i = j
                End If
            End If

        Case Else
            i = i + 1
        End Select

        shA = 0: shB = 0: qualified = False                 ' a sheet name applies to one reference
NextToken:
    Loop
End Sub

' ----------------------------------------------------------------------------
'  Pieces
' ----------------------------------------------------------------------------
Private Function IsWordChar(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    Dim a As Long
    a = AscW(ch)                                            ' negative above &H7FFF
    Select Case a
        Case 65 To 90, 97 To 122, 48 To 57, 95, 46, 92, 63: IsWordChar = True     ' A-Z a-z 0-9 _ . \ ?
        Case 0 To 127: IsWordChar = False
        Case Else: IsWordChar = True                        ' accented and Greek letters
    End Select
End Function

' Is a word here the NAME of a variable? In LAMBDA(x, y, body) and LET(x, 1, y, 2, body) such a word is
' followed by a comma; the body is last, so it never is. In LET they are the 1st, 3rd, 5th ... arguments.
Private Function Declares(ByVal fn As Long, ByVal arg As Long, ByVal nextCh As String) As Boolean
    If nextCh <> "," Then Exit Function
    Declares = (fn = FN_LAMBDA) Or (fn = FN_LET And arg Mod 2 = 1)
End Function

Private Sub AddVar(ByVal w As String, ByVal depth As Long, ByVal live As Boolean)
    mVarCount = mVarCount + 1
    If mVarCount > UBound(mVars) Then ReDim Preserve mVars(1 To mVarCount * 2)
    mVars(mVarCount).name = LCase$(w)
    mVars(mVarCount).depth = depth
    mVars(mVarCount).live = live
End Sub

Private Function IsVar(ByVal w As String) As Boolean
    Dim n As Long
    w = LCase$(w)
    For n = mVarCount To 1 Step -1
        If mVars(n).live Then
            If mVars(n).name = w Then IsVar = True: Exit Function
        End If
    Next n
End Function

Private Sub StartVars(ByVal depth As Long)
    Dim n As Long
    For n = mVarCount To 1 Step -1
        If mVars(n).depth < depth Then Exit For
        mVars(n).live = True
    Next n
End Sub

' The closing bracket ends the variables declared inside it.
Private Sub DropVars(ByVal depth As Long)
    Do While mVarCount > 0
        If mVars(mVarCount).depth < depth Then Exit Do
        mVarCount = mVarCount - 1
    Loop
End Sub

' The first character from i on that is not a space or a line break.
Private Function NextChar(ByVal f As String, ByVal i As Long) As String
    Do While i <= Len(f)
        NextChar = Mid$(f, i, 1)
        If NextChar <> " " And NextChar <> vbLf And NextChar <> vbCr Then Exit Function
        i = i + 1
    Loop
    NextChar = ""
End Function

' Skips the dot of the ".:" in A1.:A9; otherwise the position is unchanged.
Private Function TrimDot(ByVal f As String, ByVal i As Long) As Long
    TrimDot = i
    If Mid$(f, i, 2) = ".:" Then TrimDot = i + 1
End Function

' Position just after the closing quote; a doubled quote inside is a literal one.
Private Function SkipQuoted(ByVal f As String, ByVal i As Long, ByVal q As String) As Long
    Dim j As Long
    j = i + 1
    Do
        j = InStr(j, f, q)
        If j = 0 Then
            SkipQuoted = Len(f) + 1
            Exit Function
        End If
        If Mid$(f, j + 1, 1) <> q Then Exit Do
        j = j + 2
    Loop
    SkipQuoted = j + 1
End Function

' Position just after the matching "]". In a table column name ' escapes the next character.
Private Function SkipBrackets(ByVal f As String, ByVal i As Long) As Long
    Dim depth As Long, ch As String
    Do While i <= Len(f)
        ch = Mid$(f, i, 1)
        If ch = "'" Then
            i = i + 1
        ElseIf ch = "[" Then
            depth = depth + 1
        ElseIf ch = "]" Then
            depth = depth - 1
            If depth = 0 Then Exit Do
        End If
        i = i + 1
    Loop
    SkipBrackets = i + 1
End Function

' RC, R1C1, R[-1]C[2], R5 (a row), C[1] (a column). Returns the position after it, 0 if not one.
Private Function ReadCell(ByVal f As String, ByVal i As Long, ByRef r As TRef) As Long
    Dim ch As String, hasR As Boolean, hasC As Boolean, v As Long, rel As Boolean
    ch = UCase$(Mid$(f, i, 1))
    If ch <> "R" And ch <> "C" Then Exit Function
    If ch = "R" Then
        i = ReadAxis(f, i + 1, v, rel)
        r.r1 = v: r.r1Rel = rel: r.r2 = v: r.r2Rel = rel
        hasR = True
    End If
    If UCase$(Mid$(f, i, 1)) = "C" Then
        i = ReadAxis(f, i + 1, v, rel)
        r.c1 = v: r.c1Rel = rel: r.c2 = v: r.c2Rel = rel
        hasC = True
    End If
    If TrimDot(f, i) = i And IsWordChar(Mid$(f, i, 1)) Or Mid$(f, i, 1) = "(" Or Mid$(f, i, 1) = "!" Then Exit Function
    If Not hasC Then r.whole = True: r.c1 = 1: r.c2 = MAX_COL
    If Not hasR Then r.whole = True: r.r1 = 1: r.r2 = MAX_ROW
    ReadCell = i
End Function

' The number after R or C: "5" absolute, "[-2]" relative, nothing = same row / column.
Private Function ReadAxis(ByVal f As String, ByVal i As Long, ByRef v As Long, ByRef rel As Boolean) As Long
    Dim j As Long
    v = 0: rel = True
    If Mid$(f, i, 1) = "[" Then
        j = InStr(i, f, "]")
        If j > i + 1 Then
            If Not (Mid$(f, i + 1, j - i - 1) Like "*[!0-9-]*") Then
                v = CLng(Mid$(f, i + 1, j - i - 1))
                i = j + 1
            End If
        End If
    ElseIf Mid$(f, i, 1) Like "[0-9]" Then
        j = i
        Do While Mid$(f, j, 1) Like "[0-9]"
            j = j + 1
        Loop
        If j - i <= 7 Then v = CLng(Mid$(f, i, j - i)): rel = False: i = j
    End If
    ReadAxis = i
End Function

' Sheet1:Sheet3!  -- on success w becomes "Sheet1:Sheet3" and nextPos is after the "!".
Private Function SheetSpan(ByVal f As String, ByVal colon As Long, ByRef w As String, ByRef nextPos As Long) As Boolean
    Dim j As Long
    j = colon + 1
    Do While j <= Len(f)
        If Not IsWordChar(Mid$(f, j, 1)) Then Exit Do
        j = j + 1
    Loop
    If j > colon + 1 And Mid$(f, j, 1) = "!" Then
        w = w & Mid$(f, colon, j - colon)
        nextPos = j + 1
        SheetSpan = True
    End If
End Function

' Sets shA/shB to the sheet(s); -1 means another workbook.
Private Sub SetSheet(ByVal w As String, ByRef p As TParsed, ByRef shA As Long, ByRef shB As Long)
    Dim k As Long
    shA = Lookup(mSheets, "k" & w)
    shB = shA
    If shA > 0 Then Exit Sub
    k = InStr(w, ":")
    If k > 0 And InStr(w, "[") = 0 And InStr(w, "\") = 0 Then
        shA = Lookup(mSheets, "k" & Left$(w, k - 1))
        shB = Lookup(mSheets, "k" & Mid$(w, k + 1))
        If shA > 0 And shB > 0 Then
            If shB < shA Then k = shA: shA = shB: shB = k
            Exit Sub
        End If
    End If
    shA = -1: shB = -1
    p.external = BookName(w)
End Sub

Private Function BookName(ByVal w As String) As String
    Dim a As Long, b As Long
    a = InStr(w, "["): b = InStr(w, "]")
    If a > 0 And b > a Then
        BookName = Mid$(w, a + 1, b - a - 1)
    Else
        BookName = Mid$(w, InStrRev(w, "\") + 1)
    End If
End Function

Private Function FindName(ByVal w As String, ByVal ownSheet As Long, ByVal sheet As Long) As Long
    If sheet < 0 Then Exit Function
    FindName = Lookup(mNames, IIf(sheet > 0, sheet, ownSheet) & "!" & w)
    If FindName = 0 Then FindName = Lookup(mNames, "0!" & w)
End Function

Private Sub PushRef(ByRef p As TParsed, ByRef r As TRef)
    p.nRefs = p.nRefs + 1
    If p.nRefs > UBound(p.refs) Then ReDim Preserve p.refs(1 To p.nRefs * 2)
    p.refs(p.nRefs) = r
End Sub

Private Sub AddNameRef(ByRef p As TParsed, ByVal idx As Long, ByVal isCall As Boolean)
    Dim r As TRef
    r.kind = REF_NAME: r.item = idx: r.isCall = isCall
    PushRef p, r
End Sub

' spec: what is between the outer brackets, e.g. Amount  @Amount  [#Headers],[Amount]  [A]:[B]
Private Sub AddTableRef(ByRef p As TParsed, ByVal idx As Long, ByVal spec As String)
    Dim r As TRef, i As Long, j As Long, piece As String, pos As Long
    p.hasRef = True
    r.kind = REF_TABLE: r.item = idx: r.part = PART_BODY
    If Left$(spec, 1) = "@" Then r.part = PART_THISROW: spec = Mid$(spec, 2)
    If InStr(spec, "[") = 0 Then
        If Len(spec) > 0 Then ApplyPiece r, idx, spec
    Else
        i = InStr(spec, "[")
        Do While i > 0
            j = SkipBrackets(spec, i)
            piece = Mid$(spec, i + 1, j - i - 2)
            ApplyPiece r, idx, piece
            i = InStr(j, spec, "[")
        Loop
    End If
    PushRef p, r
End Sub

Private Sub ApplyPiece(ByRef r As TRef, ByVal idx As Long, ByVal piece As String)
    Dim pos As Long
    Select Case LCase$(piece)
        Case "#all": r.part = PART_ALL
        Case "#this row": r.part = PART_THISROW
        Case "#headers": r.part = PART_HEADERS
        Case "#totals": r.part = PART_TOTALS
        Case "#data": r.part = PART_BODY
        Case Else
            pos = Lookup(mColumns, idx & "|" & Unescape(piece))
            If pos > 0 Then
                If r.c1 = 0 Then r.c1 = pos
                r.c2 = pos
            End If
    End Select
End Sub

Private Function Unescape(ByVal s As String) As String
    Dim i As Long, out As String
    If InStr(s, "'") = 0 Then Unescape = s: Exit Function
    i = 1
    Do While i <= Len(s)
        If Mid$(s, i, 1) = "'" Then i = i + 1
        out = out & Mid$(s, i, 1)
        i = i + 1
    Loop
    Unescape = out
End Function
