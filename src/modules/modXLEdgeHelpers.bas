Attribute VB_Name = "modXLEdgeHelpers"
Option Explicit

' ============================================================================
'  modXLEdgeHelpers
'  Small, dependency-free helpers shared by the XL Edge ribbon macros.
'
'  Why a separate module: the same four guards (is there a selection, is the
'  range blank, is the user sure, turn formulas into values) were being
'  rewritten inline in every macro that needed them, each time slightly
'  differently. One copy means one place to fix.
'
'  Nothing in here touches the ribbon, a form, or AddInStorage, so it can be
'  imported into any project on its own.
' ============================================================================

' How the temporary copies made by OpenToRead are named (and recognised again).
Private Const READ_COPY As String = "XL Edge reading "

' ----------------------------------------------------------------------------
'  Selection guards
' ----------------------------------------------------------------------------

' Standard opening line for a range macro:
'
'     If Not GetSelectionRange(rg, True, "My Tool") Then Exit Sub
'
' Returns False (and has already told the user why) when there is no range
' selected, or when singleAreaOnly is True and the user Ctrl-picked several
' blocks. rg is only Set when the function returns True.
Public Function GetSelectionRange(ByRef rg As Range, _
                                  Optional ByVal singleAreaOnly As Boolean = True, _
                                  Optional ByVal title As String = "XL Edge") As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell

    Set rg = Nothing

    ' TypeName rather than TypeOf: TypeOf raises on a Nothing selection, which
    ' is exactly the case being guarded against.
    If TypeName(Application.Selection) <> "Range" Then
        MsgBox "Please select a range of cells first.", vbExclamation, title
        Exit Function
    End If

    Set rg = Application.Selection

    If singleAreaOnly Then
        If rg.Areas.count > 1 Then
            MsgBox "Please select a single block of cells." & vbCrLf & vbCrLf & _
                   "This tool works out what to do from the shape of the selection, " & _
                   "so it cannot run across several separate blocks.", _
                   vbExclamation, title
            Set rg = Nothing
            Exit Function
        End If
    End If

    GetSelectionRange = True
End Function

' True when the range holds nothing at all.
'
' CountA counts a formula that returns "" as OCCUPIED. That is deliberate: a
' row of formulas showing blanks is not an empty row, and deleting it would
' throw away work.
Public Function IsBlankRange(ByVal rg As Range) As Boolean
    If rg Is Nothing Then
        IsBlankRange = True
    Else
        IsBlankRange = (Application.WorksheetFunction.CountA(rg) = 0)
    End If
End Function

' The cells of rg that are blank, hold typed values or hold formulas - and never a cell
' outside rg. kind and valueKind are the arguments of SpecialCells. Nothing when there are none.
'
' Why not call SpecialCells directly: given ONE cell, it searches the whole sheet. With a
' single cell selected, Multiply by 1000 changed every number on the sheet (fixed in 2.47).
Public Function CellsOfType(ByVal rg As Range, ByVal kind As XlCellType, _
                            Optional ByVal valueKind As Long = 0) As Range
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim found As Range
    If rg Is Nothing Then Exit Function
    On Error Resume Next                                ' "No cells were found" is an error
    If valueKind = 0 Then
        Set found = rg.SpecialCells(kind)
    Else
        Set found = rg.SpecialCells(kind, valueKind)
    End If
    If Not found Is Nothing Then Set CellsOfType = Application.Intersect(found, rg)
End Function

' ----------------------------------------------------------------------------
'  Reading and writing formulas and text without changing what they mean
' ----------------------------------------------------------------------------

' The formulas of rg, as one value or a grid. Formula2 is the property that understands
' dynamic arrays: writing =SEQUENCE(3) through the older Formula turns it into =@SEQUENCE(3)
' and the spilled cells are lost. Excel 2016 and 2019 have only Formula.
Public Function CellFormulas(ByVal rg As Range) As Variant
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim o As Object
    Set o = rg
    On Error GoTo older
    CellFormulas = o.Formula2
    Exit Function
older:
    CellFormulas = rg.formula
End Function

Public Sub WriteFormulas(ByVal rg As Range, ByVal v As Variant)
    Dim o As Object
    Set o = rg
    If HasFormula2() Then o.Formula2 = v Else rg.formula = v
End Sub

Private Function HasFormula2() As Boolean
    Static known As Long                                ' 0 not asked yet, 1 yes, 2 no
    Dim o As Object, x As Variant
    If known = 0 Then
        known = 2
        On Error Resume Next
        Set o = ThisWorkbook.Worksheets(1).Range("A1")
        x = o.Formula2
        If Err.Number = 0 Then known = 1
    End If
    HasFormula2 = (known = 1)
End Function

' One cell's value is a single value, several cells' a grid. Always a grid from here on.
Public Function CellGrid(ByVal v As Variant) As Variant
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim g(1 To 1, 1 To 1) As Variant
    If IsArray(v) Then
        CellGrid = v
    Else
        g(1, 1) = v
        CellGrid = g
    End If
End Function

' True for a cell filled by a dynamic array whose formula is in another cell.
Public Function IsSpilledCell(ByVal c As Range) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim o As Object
    Set o = c
    On Error Resume Next                                ' Excel 2016 and 2019 have no spilling
    If o.HasSpill Then IsSpilledCell = (o.SpillParent.Address <> c.Address)
End Function

' False for cells that share one old-style {array} formula or are filled by another cell's formula:
' changing one of them alone is refused by Excel or breaks the whole block.
Public Function CanRewrite(ByVal c As Range) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    If c.HasArray Then If c.CurrentArray.CountLarge > 1 Then Exit Function
    CanRewrite = Not IsSpilledCell(c)
End Function

' True when Excel would turn this text into something else if it were typed into a cell:
' a number, a date, TRUE, an error or a formula.
Public Function ReadsAsSomethingElse(ByVal s As String) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim u As String
    If Len(s) = 0 Then Exit Function
    u = UCase$(Trim$(s))
    ReadsAsSomethingElse = IsNumeric(s) Or IsDate(s) Or u = "TRUE" Or u = "FALSE" _
                           Or InStr(1, "=+-@'#", Left$(s, 1)) > 0 _
                           Or u Like "#*[/:%]*"
End Function

' Text a command has changed, ready to write to a cell. Account codes stay codes: "00123", or a
' number too long for Excel's 15 digits, is written as text. Before 2.47, Trim Spaces and the
' case commands turned the text 00123 into the number 123.
Public Function KeepAsText(ByVal s As String) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    KeepAsText = s
    If Not IsNumeric(s) Then Exit Function
    If s Like "0#*" Or Len(s) > 15 Then KeepAsText = "'" & s
End Function

' ----------------------------------------------------------------------------
'  Confirmation dialogs
' ----------------------------------------------------------------------------

' For anything that destroys data. Defaults to No, so a stray Enter is safe.
Public Function ConfirmDestructive(ByVal msg As String, ByVal title As String) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    ConfirmDestructive = (MsgBox(msg, vbYesNo Or vbExclamation Or vbDefaultButton2, title) = vbYes)
End Function

' For anything reversible. Replaces the old "type Y or N" input boxes, which
' were case sensitive -- typing a lower case y silently did nothing.
Public Function ConfirmProceed(ByVal msg As String, ByVal title As String) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    ConfirmProceed = (MsgBox(msg, vbYesNo Or vbQuestion, title) = vbYes)
End Function

' ----------------------------------------------------------------------------
'  Formulas to values
' ----------------------------------------------------------------------------

' Replaces every formula in rg with its current value.
'
' Note what is NOT used here: Range.HasFormula. On a range holding both
' formulas and constants it returns Null, and "If Null Then" is False -- so
' "If rg.HasFormula Then rg.Value = rg.Value" quietly does nothing on exactly
' the sheets people run it on. SpecialCells has no such trap.
'
' areasFailed counts blocks that refused to convert. In practice that means a
' multi-cell array (CSE) formula, where Excel will not let part of an array be
' changed. Those are skipped rather than aborting the whole run.
Public Sub ConvertFormulasToValues(ByVal rg As Range, _
                                   ByRef cellsDone As Long, _
                                   ByRef areasFailed As Long)
    Dim fx As Range, ar As Range, c As Range, block As Range
    Dim o As Object, v As Variant

    Set fx = CellsOfType(rg, xlCellTypeFormulas)
    If fx Is Nothing Then Exit Sub

    ' Dynamic arrays first: the results in the other cells vanish with the formula, so the whole
    ' spilled block is written back as values.
    If AnySpill(fx) Then
        For Each c In fx.Cells
            Set o = c
            Set block = Nothing
            On Error Resume Next
            If o.HasSpill Then If o.SpillParent.Address = c.Address Then Set block = o.SpillingToRange
            On Error GoTo 0
            If Not block Is Nothing Then
                v = ValuesToType(block.Value2)
                c.ClearContents
                block.Value2 = v
                cellsDone = cellsDone + 1
            End If
        Next c
        Set fx = CellsOfType(rg, xlCellTypeFormulas)
        If fx Is Nothing Then Exit Sub
    End If

    For Each ar In fx.Areas
        On Error Resume Next
        Err.Clear
        ar.Value2 = ValuesToType(ar.Value2)
        If Err.Number <> 0 Then
            areasFailed = areasFailed + 1
            Err.Clear
        Else
            cellsDone = cellsDone + ar.Cells.count
        End If
        On Error GoTo 0
    Next ar
End Sub

' Asked block by block: for cells in several blocks, HasSpill answers only for some of them.
Private Function AnySpill(ByVal rg As Range) As Boolean
    Dim ar As Range, o As Object, v As Variant
    On Error Resume Next                                ' Excel 2016 and 2019 have no spilling
    For Each ar In rg.Areas
        Set o = ar
        v = False
        v = o.HasSpill
        If IsNull(v) Then v = True
        If v Then AnySpill = True: Exit Function
    Next ar
End Function

' Values ready to be written where formulas were. A formula that returns the text 00123 must leave
' the text 00123, not the number 123. (Value2, not Value: Value rounds cells formatted as currency
' to 4 decimals.)
Private Function ValuesToType(ByVal v As Variant) As Variant
    Dim r As Long, k As Long
    If Not IsArray(v) Then
        If VarType(v) = vbString Then If ReadsAsSomethingElse(CStr(v)) Then v = "'" & v
    Else
        For r = 1 To UBound(v, 1)
            For k = 1 To UBound(v, 2)
                If VarType(v(r, k)) = vbString Then If ReadsAsSomethingElse(CStr(v(r, k))) Then v(r, k) = "'" & v(r, k)
            Next k
        Next r
    End If
    ValuesToType = v
End Function

' ----------------------------------------------------------------------------
'  Add-in plumbing
' ----------------------------------------------------------------------------

' OnKey and OnTime resolve a bare procedure name against the ACTIVE workbook,
' not the add-in. From an .XLAM that means the name is never found and the
' shortcut silently does nothing. Qualifying it with the add-in's own file
' name is what makes it resolve.
Public Function QualifiedMacro(ByVal procName As String) As String
    QualifiedMacro = "'" & ThisWorkbook.name & "'!" & procName
End Function

' ----------------------------------------------------------------------------
'  Error reporting
' ----------------------------------------------------------------------------

' The standard tail for a macro that has entered fast mode:
'
'     On Error GoTo CleanUp
'     AppStateManager.FastModeOn
'     ...work...
' CleanUp:
'     errNum = Err.Number
'     errTxt = Err.description
'     AppStateManager.FastModeOff
'     ReportError errNum, errTxt, TITLE_TXT
'
' Err must be read into locals BEFORE FastModeOff runs -- reading it afterwards
' means reading it across an intervening procedure call, which works right up
' until the day something in that call touches Err.
'
' Does nothing when errNum is 0, so the same line serves the success path.
Public Sub ReportError(ByVal errNum As Long, ByVal errTxt As String, ByVal title As String)
    If errNum = 0 Then Exit Sub
    MsgBox title & " could not finish." & vbCrLf & vbCrLf & _
           "Error " & errNum & ": " & errTxt, vbExclamation, title
End Sub

' Trims a string the way the "Trim Spaces" button promises: leading and
' trailing spaces removed AND runs of spaces inside the text collapsed to one.
'
' VBA's own Trim() only does the ends. WorksheetFunction.Trim is the one that
' collapses internal runs.
'
' Chr(160) -- the non-breaking space -- is converted to an ordinary space
' first. It arrives with anything pasted from a web page or a PDF, is
' indistinguishable on screen, and defeats every trim there is. It is the usual
' reason two account names that look identical refuse to match.
Public Function CleanSpaces(ByVal s As String) As String
    If InStr(1, s, Chr$(160)) > 0 Then s = Replace(s, Chr$(160), " ")
    CleanSpaces = Application.WorksheetFunction.Trim(s)
End Function

' True when the running procedure was called from a worksheet cell (as a formula
' function). Excel lets any workbook's formulas call a loaded add-in's Public
' Functions, so functions that read XL Edge's data, touch files or act start with
'     If modXLEdgeHelpers.FromCell() Then Exit Function
' and give a formula nothing. (Option Private Module does NOT stop this - tested.)
Public Function FromCell() As Boolean
    On Error Resume Next
    FromCell = (TypeName(Application.Caller) = "Range")
End Function

' ----------------------------------------------------------------------------
'  Reading a workbook the user picked, without disturbing what they have open
'
'  Excel cannot open two workbooks with the same name, even from different
'  folders, and refuses a file that is showing in Protected View. Closing after
'  reading is just as risky: when the file was already open, that closes the
'  user's own window and drops unsaved edits. So:
'    - already open: read it as it stands, and leave it open
'    - otherwise:    read a temporary copy under a name nothing else has
'  Macros in the file are never run.
'
'      Set wb = OpenToRead(path, mustClose)
'      ...
'      CloseAfterReading wb, mustClose          ' also on the error path
' ----------------------------------------------------------------------------
Public Function OpenToRead(ByVal path As String, ByRef mustClose As Boolean) As Workbook
    If FromCell() Then Exit Function                    ' never from a worksheet cell
    Dim wb As Workbook, copyPath As String, dot As Long
    Dim security As MsoAutomationSecurity, errNo As Long, errText As String

    mustClose = False
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Then
            Set OpenToRead = wb
            Exit Function
        End If
    Next wb

    dot = InStrRev(path, ".")
    If dot = 0 Then dot = Len(path) + 1
    Randomize
    copyPath = Environ$("TEMP") & "\" & READ_COPY & Format$(Now, "yyyymmdd-hhnnss") & "-" & _
               CStr(Int(Rnd * 1000000)) & Mid$(path, dot)

    security = Application.AutomationSecurity
    On Error GoTo Failed
    ' CopyFile, not FileCopy: VBA's own FileCopy refuses a file that is open somewhere.
    CreateObject("Scripting.FileSystemObject").CopyFile path, copyPath
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    Set wb = Nothing
    Set wb = Application.Workbooks.Open(fileName:=copyPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Application.AutomationSecurity = security
    If wb Is Nothing Then Err.Raise vbObjectError + 513, , "Excel did not open the file."
    mustClose = True
    Set OpenToRead = wb
    Exit Function

Failed:
    errNo = Err.Number
    errText = Err.description
    Application.AutomationSecurity = security
    DeleteReadCopy copyPath
    Err.Raise errNo, "OpenToRead", errText
End Function

Public Sub CloseAfterReading(ByVal wb As Workbook, ByVal mustClose As Boolean)
    Dim p As String
    If wb Is Nothing Or Not mustClose Then Exit Sub
    p = wb.FullName
    wb.Close SaveChanges:=False
    DeleteReadCopy p
End Sub

' Deletes only a copy that OpenToRead made: the name is checked first.
Private Sub DeleteReadCopy(ByVal p As String)
    On Error Resume Next
    If InStr(1, p, "\" & READ_COPY, vbTextCompare) = 0 Then Exit Sub
    If Len(Dir$(p)) = 0 Then Exit Sub
    SetAttr p, vbNormal
    Kill p
End Sub
