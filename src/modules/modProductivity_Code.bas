Attribute VB_Name = "modProductivity_Code"
Option Explicit

' DEFAULT_ROW_HEIGHT, DEFAULT_COLUMN_WIDTH and
' myFooter moved to tblConstants on the add-in's reference sheet. They are
' still visible here as global Property Get procedures in AddInStorage, so
' every reference below is unchanged. Edit them from the XL Edge settings
' form, not in code.
'
' Note: myFooter now returns the "&<size>" point-size code plus the prose,
' assembled from two settings (myFooter and FOOTER_FONT_SIZE). The table
' stores readable text only.



Private Sub ApplyFactorToSelection(ByVal title As String, ByVal factor As Double, Optional ByVal divide As Boolean)
'Multiplies (or divides) the typed numbers in the selection. Formulas and dates are left alone.
'
'Each block of numbers is read and written by itself. Before 2.47 a selection with a gap in it
'(a formula, a blank) was read as its first block only, and those values were written over the
'other blocks; and with one cell selected, every number on the sheet was changed.

    Dim rg As Range, cellsToDo As Range, area As Range
    Dim v As Variant, typed As Variant
    Dim r As Long, c As Long, n As Long
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, title) Then Exit Sub
    Set cellsToDo = CellsOfType(rg, xlCellTypeConstants, xlNumbers)
    If cellsToDo Is Nothing Then
        MsgBox "There are no typed numbers in the selection.", vbInformation, title
        Exit Sub
    End If
    If Not modUndo.Remember(title, cellsToDo, modUndo.UW_CONTENT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    For Each area In cellsToDo.Areas
        v = CellGrid(area.Value2)
        typed = CellGrid(area.value)                  ' .Value says which numbers are dates
        For r = 1 To UBound(v, 1)
            For c = 1 To UBound(v, 2)
                If VarType(v(r, c)) = vbDouble And VarType(typed(r, c)) <> vbDate Then
                    If divide Then v(r, c) = v(r, c) / factor Else v(r, c) = v(r, c) * factor
                    n = n + 1
                End If
            Next c
        Next r
        area.Value2 = v
    Next area

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportError errNum, errTxt, title
    If errNum = 0 And n = 0 Then MsgBox "The selection holds dates but no other typed numbers.", vbInformation, title
End Sub


Sub MultiplyBy1000(control As IRibbonControl)
    ApplyFactorToSelection "Multiply by 1000", 1000
End Sub



Sub DivideBy1000(control As IRibbonControl)
    ApplyFactorToSelection "Divide by 1000", 1000, True
End Sub


Sub MultiplyByUserInput(control As IRibbonControl)
    Const TITLE_TXT As String = "Multiply Range"
    Dim factor As Double

    If Not modPrompts.AskNumber(TITLE_TXT, "Multiply the typed numbers in the selection by:", "", factor, _
                                "Formulas and dates are left alone.", False, True) Then Exit Sub
    ApplyFactorToSelection TITLE_TXT, factor
End Sub


Sub DivideByUserInput(control As IRibbonControl)
    Const TITLE_TXT As String = "Divide Range"
    Dim divisor As Double

    If Not modPrompts.AskNumber(TITLE_TXT, "Divide the typed numbers in the selection by:", "", divisor, _
                                "Formulas and dates are left alone.", False, True) Then Exit Sub
    ApplyFactorToSelection TITLE_TXT, divisor, True
End Sub


Public Sub FormatSelectedColumns(control As IRibbonControl)
    Dim errNum As Long
    Dim errTxt As String

    Dim ws As Worksheet
    Dim rngSel As Range
    Dim targetRange As Range
    Dim rngUsed As Range
    
    Dim formatChoice As Long
    Dim modeChoice As Long
    Dim formatString As String
    

    ' Validate selection
    If Not TypeOf Application.Selection Is Range Then Exit Sub
    Set rngSel = Application.Selection
    Set ws = rngSel.Worksheet

    formatChoice = 1
    modeChoice = 1
    If Not modPrompts.AskChoice("Format Selected Column", "Number format:", _
            Array("Comma", "Currency", "Percent", "Multiple", "Variance", "Variance percent", "Factor", "Date", "Year"), _
            formatChoice, Array("The selected cells", "The whole column, used rows only"), modeChoice) Then Exit Sub

    Select Case formatChoice
        Case 1
            formatString = "_(#,##0_);(#,##0);_(""-""_);_(@_)"
        Case 2
            formatString = "_($#,##0_);($#,##0);_(""-""_);_(@_)"
        Case 3
            formatString = "_(#,##0.0%_);(#,##0.0%);_(#,##0.0%_);_(@_)"
        Case 4
            formatString = "_(0x_);(0x);_(""-""_);_(@_)"
        Case 5
            formatString = "[Color10]" & ChrW(&H25B2) & "_(#,##0_);[Red]" & ChrW(&H25BC) & "(#,##0);_(""-""_);_(@_)"
        Case 6
            formatString = "[Color10]" & ChrW(&H25B2) & "_(#,##0.0%_);[Red]" & ChrW(&H25BC) & "(#,##0.0%);_(#,##0.0%_);_(@_)"
        Case 7
            formatString = "_(###0.0000_);(###0.0000);_(""-""_);_(@_)"
        Case 8
            formatString = "mm/dd/yyyy;@"
        Case 9
            formatString = "0000"
    End Select

    ' -------------------------
    ' BUILD TARGET RANGE
    ' -------------------------
    If modeChoice = 2 Then
        ' ? Column Mode (USED ROWS ONLY — optimized)
        Set rngUsed = ws.UsedRange
        Set targetRange = Intersect(rngSel.EntireColumn, rngUsed)
        
        If targetRange Is Nothing Then Exit Sub
    Else
        ' ? Default Range Mode
        Set targetRange = rngSel
    End If

    ' -------------------------
    ' APPLY FORMAT
    ' -------------------------
    If Not modUndo.Remember("Format Selected Column", targetRange, modUndo.UW_NUMFMT) Then Exit Sub

    On Error GoTo CleanUp
    AppStateManager.FastModeOn

    targetRange.NumberFormat = formatString

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportError errNum, errTxt, "Format Selected Column"

End Sub



Sub ColumnWidthsPaste(control As IRibbonControl)

    Dim src As Range
    Dim destTopLeft As Range
    Dim dest As Range
    Dim i As Long
    Dim srcWS As Worksheet, destWS As Worksheet
    
    On Error GoTo CleanFail
    
    '-----------------------------
    ' 1) Validate source selection
    '-----------------------------
    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a cell range first.", vbExclamation, "Copy Column Widths"
        Exit Sub
    End If
    
    Set src = Selection
    
    ' Disallow multi-area selections (e.g., Ctrl+Click disjoint ranges)
    If src.Areas.count > 1 Then
        MsgBox "Please select a single, contiguous range (not multiple areas).", _
               vbExclamation, "Copy Column Widths"
        Exit Sub
    End If
    
    ' Guard against empty selection (rare, but defensive)
    If src.Cells.CountLarge = 0 Then
        MsgBox "Your selection appears to be empty.", vbExclamation, "Copy Column Widths"
        Exit Sub
    End If
    
    Set srcWS = src.Worksheet
    
    '---------------------------------------------
    ' 2) Prompt for destination top-left cell only
    '---------------------------------------------
    ' Application.InputBox with Type:=8 returns a Range object.
    Set destTopLeft = Application.InputBox( _
        prompt:="Select the TOP-LEFT cell of the destination range." & vbCrLf & _
                "The destination range will automatically resize to match the source selection (" & _
                src.rows.count & " rows x " & src.Columns.count & " columns).", _
        title:="Copy Column Widths (No Clipboard)", _
        Type:=8)
    
    ' If user clicks Cancel, InputBox returns False (as a Variant),
    ' but because we're assigning to a Range, it raises an error.
    ' We handle cancel via error handler below and a specific check here.
    If destTopLeft Is Nothing Then
        Exit Sub
    End If
    
    Set destWS = destTopLeft.Worksheet
    
    '---------------------------------------------------
    ' 3) Build destination range to match source dimensions
    '---------------------------------------------------
    ' Ensure destination will not exceed worksheet bounds.
    If destTopLeft.Row + src.rows.count - 1 > destWS.rows.count Then
        MsgBox "Destination range would extend past the bottom of the worksheet.", _
               vbCritical, "Copy Column Widths"
        Exit Sub
    End If
    
    If destTopLeft.Column + src.Columns.count - 1 > destWS.Columns.count Then
        MsgBox "Destination range would extend past the right edge of the worksheet.", _
               vbCritical, "Copy Column Widths"
        Exit Sub
    End If
    
    Set dest = destWS.Range(destTopLeft, _
                            destWS.Cells(destTopLeft.Row + src.rows.count - 1, _
                                         destTopLeft.Column + src.Columns.count - 1))
    
    '----------------------------------------
    ' 4) Prevent overlap (only meaningful on same sheet)
    '----------------------------------------
    If srcWS Is destWS Then
        If Not Intersect(src, dest) Is Nothing Then
            MsgBox "Source and destination ranges overlap. Please choose a different destination.", _
                   vbCritical, "Copy Column Widths"
            Exit Sub
        End If
    End If
    
    '----------------------------------------
    ' 5) Copy column widths WITHOUT clipboard
    '----------------------------------------
    If Not modUndo.Remember("Copy Column Widths", dest, modUndo.UW_COLS) Then Exit Sub
    AppStateManager.FastModeOn
    
    ' Copy each column width from source to destination.
    ' Note: ColumnWidth is a property of the entire column (not just the cells),
    ' and Excel applies it at the column level on the destination worksheet.
    For i = 1 To src.Columns.count
        destWS.Columns(destTopLeft.Column + i - 1).ColumnWidth = _
            srcWS.Columns(src.Column + i - 1).ColumnWidth
    Next i
    
    AppStateManager.FastModeOff
    modUndo.Offer
    
    MsgBox "Column widths copied successfully (no clipboard used).", _
           vbInformation, "Copy Column Widths"
    Exit Sub

CleanFail:
    ' Handle common cancel case and unexpected errors defensively.
    AppStateManager.FastModeOff
    
    If Err.Number = 424 Or Err.Number = 13 Or Err.Number = 1004 Then
        ' These are common when InputBox is cancelled or invalid selection is made.
        ' We'll exit quietly or with a gentle notice depending on context.
        ' If cancelled, Err 424/13/1004 may occur depending on Excel version/context.
        Exit Sub
    End If
    
    MsgBox "An unexpected error occurred:" & vbCrLf & _
           Err.Number & " - " & Err.description, _
           vbCritical, "Copy Column Widths"

End Sub


Sub ExactFormulaCopy(control As IRibbonControl)

    Dim src As Range
    Dim destTopLeft As Range
    Dim dest As Range
    Dim srcWS As Worksheet, destWS As Worksheet
    Dim r As Long, c As Long
    Dim srcCell As Range, destCell As Range
    Dim response As VbMsgBoxResult

    On Error GoTo CleanFail

    '-----------------------------
    ' 1) Validate source selection
    '-----------------------------
    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a cell range first.", vbExclamation, "Copy Formulas Exactly"
        Exit Sub
    End If

    Set src = Selection

    ' Require a single contiguous block (no multi-area selections)
    If src.Areas.count > 1 Then
        MsgBox "Please select a single, contiguous range (not multiple separate areas).", _
               vbExclamation, "Copy Formulas Exactly"
        Exit Sub
    End If

    If src.Cells.CountLarge = 0 Then
        MsgBox "Your selection appears to be empty.", vbExclamation, "Copy Formulas Exactly"
        Exit Sub
    End If

    ' Optional safety guard: discourage gigantic selections (defensive)
    ' Adjust threshold as desired.
    If src.Cells.CountLarge > 200000 Then
        response = MsgBox("The selected range is very large (" & Format$(src.Cells.CountLarge, "#,##0") & " cells)." & vbCrLf & _
                          "This may take a while. Continue?", _
                          vbQuestion + vbYesNo, "Copy Formulas Exactly")
        If response <> vbYes Then Exit Sub
    End If

    Set srcWS = src.Worksheet

    '-------------------------------------------------
    ' 2) Prompt for destination TOP-LEFT cell (Type:=8)
    '-------------------------------------------------
    Set destTopLeft = Application.InputBox( _
        prompt:="Select the TOP-LEFT cell of the destination." & vbCrLf & _
                "Destination will be resized to match source (" & src.rows.count & " rows x " & src.Columns.count & " columns).", _
        title:="Copy Formulas Exactly (No Clipboard)", _
        Type:=8)

    ' If user cancels, Application.InputBox(Type:=8) often raises an error,
    ' which is handled in CleanFail. This check is extra defensive.
    If destTopLeft Is Nothing Then Exit Sub

    Set destWS = destTopLeft.Worksheet

    '-------------------------------------------------------
    ' 3) Build destination range to match source dimensions
    '    and ensure it stays within worksheet boundaries
    '-------------------------------------------------------
    If destTopLeft.Row + src.rows.count - 1 > destWS.rows.count Then
        MsgBox "Destination range would extend past the bottom of the worksheet.", _
               vbCritical, "Copy Formulas Exactly"
        Exit Sub
    End If

    If destTopLeft.Column + src.Columns.count - 1 > destWS.Columns.count Then
        MsgBox "Destination range would extend past the right edge of the worksheet.", _
               vbCritical, "Copy Formulas Exactly"
        Exit Sub
    End If

    Set dest = destWS.Range(destTopLeft, _
                            destWS.Cells(destTopLeft.Row + src.rows.count - 1, _
                                         destTopLeft.Column + src.Columns.count - 1))

    '----------------------------------------
    ' 4) Prevent overlap (only on same sheet)
    '----------------------------------------
    If srcWS Is destWS Then
        If Not Intersect(src, dest) Is Nothing Then
            MsgBox "Source and destination ranges overlap." & vbCrLf & _
                   "Please choose a different destination.", _
                   vbCritical, "Copy Formulas Exactly"
            Exit Sub
        End If
    End If

    '---------------------------------------------------------
    ' 5) If destination has anything in it, confirm overwrite
    '---------------------------------------------------------
    ' CountA counts non-empty cells including cells with formulas (even if they display "").
    If Application.WorksheetFunction.CountA(dest) > 0 Then
        response = MsgBox("The destination range contains existing data (values and/or formulas)." & vbCrLf & _
                          "Do you want to overwrite it?", _
                          vbQuestion + vbYesNo, "Confirm Overwrite")
        If response <> vbYes Then Exit Sub
    End If

    '-----------------------------------------------
    ' 6 & 7) Copy formulas literally, else clear cell
    '-----------------------------------------------
    If Not modUndo.Remember("Exact Copy", dest, modUndo.UW_CONTENT) Then Exit Sub
    AppStateManager.FastModeOn

    ' Note:
    ' - We assign the formula cell-by-cell to preserve the literal A1-style text.
    ' - We do NOT use .Copy or clipboard.
    ' - If a source cell has no formula, destination cell is cleared.
    For r = 1 To src.rows.count
        For c = 1 To src.Columns.count

            Set srcCell = src.Cells(r, c)
            Set destCell = dest.Cells(r, c)

            If IsWholeArrayIn(src, srcCell) Then
                ' An old-style {array} formula: copied once, as one array, at its first cell.
                If srcCell.Address = srcCell.CurrentArray.Cells(1, 1).Address Then
                    destCell.Resize(srcCell.CurrentArray.rows.count, srcCell.CurrentArray.Columns.count).FormulaArray = srcCell.FormulaArray
                End If
            ElseIf srcCell.HasFormula And Not IsSpilledCell(srcCell) Then
                ' Copy the formula text exactly as it is written (e.g. "=A1" stays "=A1").
                WriteFormulas destCell, CellFormulas(srcCell)
            Else
                ' Source is not a formula -> clear destination per requirement.
                destCell.ClearContents
            End If

        Next c
    Next r

    AppStateManager.FastModeOff
    modUndo.Offer

    MsgBox "Formulas copied successfully (no clipboard used)." & vbCrLf & _
           "Non-formula source cells cleared in destination.", _
           vbInformation, "Copy Formulas Exactly"

    Exit Sub

CleanFail:
    ' Ensure UI settings are restored even if something goes wrong.
    AppStateManager.FastModeOff

    ' Common cancel/selection errors from InputBox(Type:=8) or invalid range selection.
    Select Case Err.Number
        Case 424, 13, 1004
            ' Exit quietly on cancel or common selection-related errors.
            Exit Sub
        Case Else
            MsgBox "An unexpected error occurred:" & vbCrLf & _
                   Err.Number & " - " & Err.description, _
                   vbCritical, "Copy Formulas Exactly"
    End Select

End Sub

Private Function IsWholeArrayIn(ByVal rg As Range, ByVal c As Range) As Boolean
    If Not c.HasArray Then Exit Function
    IsWholeArrayIn = (Intersect(rg, c.CurrentArray).CountLarge = c.CurrentArray.CountLarge)
End Function


Public Sub ChangeSumToSubTotal(control As IRibbonControl)
'Converts formulas in the selection that begin with =SUM( to =SUBTOTAL(9, ...

    Const TITLE_TXT As String = "Change SUM to SUBTOTAL"

    Dim rg As Range, c As Range, formulaCells As Range
    Dim f As String, n As Long
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, TITLE_TXT) Then Exit Sub
    If Not ConfirmProceed("Change every selected formula that starts with SUM to SUBTOTAL?", TITLE_TXT) Then Exit Sub

    Set formulaCells = CellsOfType(rg, xlCellTypeFormulas)
    If Not formulaCells Is Nothing Then
        If Not modUndo.Remember(TITLE_TXT, formulaCells, modUndo.UW_CONTENT) Then Exit Sub
        On Error GoTo CleanExit
        AppStateManager.FastModeOn
        For Each c In formulaCells.Cells
            f = CStr(CellFormulas(c))
            If UCase$(Left$(f, 5)) = "=SUM(" Then
                If CanRewrite(c) Then
                    WriteFormulas c, "=SUBTOTAL(9," & Mid$(f, 6)
                    n = n + 1
                End If
            End If
        Next c
    End If

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportError errNum, errTxt, TITLE_TXT
    If errNum = 0 And n = 0 Then MsgBox "No selected formula starts with SUM.", vbInformation, TITLE_TXT
End Sub



Sub InsertCompanyName(control As IRibbonControl)
    ' Cycles the active cell through the company names in tblCompany.
    '
    ' The list used to be a hardcoded Array() here. It now comes from the
    ' add-in's reference sheet so a user can edit it from the settings form.
    '
    ' AddInStorage.CompanyList() returns a 1-BASED array with blanks already
    ' stripped -- unlike the old Array(), which was 0-based with a deliberate
    ' empty first element. Hence no "skip the blank on wrap" special case here.

    If TypeName(Selection) <> "Range" Then Exit Sub

    Dim options As Variant
    options = AddInStorage.CompanyList()
    If Not AddInStorage.HasItems(options) Then
        MsgBox "No company names are set up yet." & vbCrLf & vbCrLf & _
               "Add them under XL Edge settings.", vbInformation, "Insert Company Name"
        Exit Sub
    End If

    Dim current As String
    current = CStr(ActiveCell.value)

    If Not modUndo.Remember("Insert Company Name", ActiveCell, modUndo.UW_CONTENT, True) Then Exit Sub

    ' Find the current value and advance one, wrapping at the end.
    Dim i As Long
    For i = LBound(options) To UBound(options)
        If StrComp(current, CStr(options(i)), vbTextCompare) = 0 Then
            If i = UBound(options) Then
                ActiveCell.value = options(LBound(options))
            Else
                ActiveCell.value = options(i + 1)
            End If
            modUndo.Offer
            Exit Sub
        End If
    Next i

    ' Cell is blank or holds something not in the list -> start at the top.
    ActiveCell.value = options(LBound(options))
    modUndo.Offer

End Sub


Sub FormatLightUnderlinetoSelectedRange(control As IRibbonControl)
'A light dashed line under every cell of the selection.

    Const TITLE_TXT As String = "Light Underline"
    Dim rg As Range

    If Not GetSelectionRange(rg, False, TITLE_TXT) Then Exit Sub
    If Not modUndo.Remember(TITLE_TXT, rg, modUndo.UW_BORDER) Then Exit Sub
    With rg.Borders(xlBottom)                         ' xlBottom is the lower side of every cell
        .LineStyle = xlDash
        .ColorIndex = xlColorIndexAutomatic
        .weight = xlThin
    End With
    modUndo.Offer
End Sub


Sub UnmergeSelectedSheets(control As IRibbonControl)
'Unmerges every merged cell on the selected sheets.

    Const TITLE_TXT As String = "Unmerge Selected Sheets"

    Dim sh As Object
    Dim startCell As Range
    Dim why As String
    Dim errNum As Long
    Dim errTxt As String

    If ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Application.Selection) = "Range" Then Set startCell = ActiveCell

    modUndo.StartUndo TITLE_TXT
    For Each sh In ActiveWindow.SelectedSheets
        If TypeOf sh Is Worksheet And Len(why) = 0 Then why = modUndo.AddToUndo(sh.UsedRange, modUndo.UW_MERGE)
    Next sh
    If Len(why) > 0 Then If Not modUndo.ConfirmWithoutUndo(TITLE_TXT, why) Then Exit Sub

    On Error GoTo CleanUp
    AppStateManager.FastModeOn

    For Each sh In ActiveWindow.SelectedSheets
        If TypeOf sh Is Worksheet Then sh.Cells.UnMerge
    Next sh

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    If Not startCell Is Nothing Then Application.GoTo startCell
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportError errNum, errTxt, TITLE_TXT
End Sub


Sub UnmergeAllSheets(control As IRibbonControl)
'Unmerges every merged cell on every worksheet in the active workbook.

    Const TITLE_TXT As String = "Unmerge All Sheets"

    Dim ws As Worksheet
    Dim why As String
    Dim errNum As Long
    Dim errTxt As String

    If ActiveWorkbook Is Nothing Then Exit Sub

    modUndo.StartUndo TITLE_TXT
    For Each ws In ActiveWorkbook.Worksheets
        If Len(why) = 0 Then why = modUndo.AddToUndo(ws.UsedRange, modUndo.UW_MERGE)
    Next ws
    If Len(why) > 0 Then If Not modUndo.ConfirmWithoutUndo(TITLE_TXT, why) Then Exit Sub

    On Error GoTo CleanUp
    AppStateManager.FastModeOn

    For Each ws In ActiveWorkbook.Worksheets
        ws.Cells.UnMerge
    Next ws

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportError errNum, errTxt, TITLE_TXT
End Sub


Sub UnmergedCellsToCenterAcross(control As IRibbonControl)
'Converts horizontal merged cells on the active sheet to Center Across
'Selection, which looks the same and behaves far better.

    Const TITLE_TXT As String = "Unmerge and Center Across"

    Dim ws As Worksheet
    Dim rng As Range
    Dim c As Range
    Dim mergedArea As Range
    Dim processed As Object      ' Dictionary to avoid reprocessing same merged area
    Dim addr As String
    Dim errNum As Long
    Dim errTxt As String

    ' Ensure we're on a worksheet
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub

    Set ws = ActiveSheet
    Set rng = ws.UsedRange
    Set processed = CreateObject("Scripting.Dictionary")
    If Not modUndo.Remember(TITLE_TXT, rng, modUndo.UW_MERGE Or modUndo.UW_ALIGN) Then Exit Sub

    On Error GoTo CleanUp
    AppStateManager.FastModeOn

    For Each c In rng
        If c.MergeCells Then
            Set mergedArea = c.MergeArea

            ' Only handle horizontal merges (one row high)
            If mergedArea.rows.count = 1 Then
                addr = mergedArea.Address

                ' Process each merged area only once
                If Not processed.Exists(addr) Then
                    processed.Add addr, True

                    mergedArea.UnMerge
                    mergedArea.HorizontalAlignment = xlCenterAcrossSelection
                End If
            End If
        End If
    Next c

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportError errNum, errTxt, TITLE_TXT
End Sub


Sub Wrap_with_Round(control As IRibbonControl)
'Wraps every selected formula in ROUND(..., n).
    Const TITLE_TXT As String = "Wrap with Round"

    Dim places As Double

    If Not modPrompts.AskNumber(TITLE_TXT, "Decimal places for ROUND:", "0", places, _
                                "A negative number rounds to tens, hundreds and so on.", True) Then Exit Sub

    WrapSelectionFormulas TITLE_TXT, "=ROUND(", "," & CStr(CLng(places)) & ")", "=ROUND"
End Sub


Sub Wrap_with_Error(control As IRibbonControl)
'Wraps every selected formula in IFERROR(..., value).
    Const TITLE_TXT As String = "Wrap with IFERROR"

    Dim v As String

    If Not modPrompts.AskText(TITLE_TXT, "Show this instead of an error:", "0", v, _
                              "Text needs its own quotes, for example ""n/a"".") Then Exit Sub
    If Len(Trim$(v)) = 0 Then Exit Sub

    WrapSelectionFormulas TITLE_TXT, "=IFERROR(", "," & v & ")", "=IFERROR"
End Sub


Sub Wrap_Parenthesis(control As IRibbonControl)
'Wraps every selected formula in a pair of parentheses.
    Const TITLE_TXT As String = "Wrap with Parenthesis"

    If Not ConfirmProceed("Wrap all selected formulas with parentheses?", _
                          TITLE_TXT) Then Exit Sub

    WrapSelectionFormulas TITLE_TXT, "=(", ")", "=("
End Sub

Sub Wrap_Flip_Sign(control As IRibbonControl)
'Wraps every selected formula in a negation.
    Const TITLE_TXT As String = "Wrap with Flip Sign"

    If Not ConfirmProceed("Flip the sign on all selected formulas?", _
                          TITLE_TXT) Then Exit Sub

    WrapSelectionFormulas TITLE_TXT, "=-(", ")", "=-("
End Sub


Sub ChangeSignforInputCells(control As IRibbonControl)
'Flips the sign of the selected non-formula numeric cells.
    Const TITLE_TXT As String = "Change Sign of Inputs"

    If Not ConfirmProceed("Flip the sign on the selected non-formula cells?", _
                          TITLE_TXT) Then Exit Sub

    ApplySignToInputCells TITLE_TXT, False
End Sub


Sub RemoveNegativeSigns(control As IRibbonControl)
'Makes the selected non-formula numeric cells positive.
    Const TITLE_TXT As String = "Remove Negative Signs"

    If Not ConfirmProceed("Remove negative signs from the selected " & _
                          "non-formula cells?", TITLE_TXT) Then Exit Sub

    ApplySignToInputCells TITLE_TXT, True
End Sub


Sub InsertSymbol(control As IRibbonControl)
    Const TITLE_TXT As String = "Insert Symbol"
    Dim tempItem As String
    Dim cel As Range
    Dim celLen As Long
    Dim symbColorIndex As Long
    Dim symbFontSize As Long
    Dim selectedRange As Range
    Dim choice As Long
    Dim symbolName As String
    
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(selectedRange, False, TITLE_TXT) Then Exit Sub
    choice = 1
    If Not modPrompts.AskChoice(TITLE_TXT, "Add this symbol to the end of each selected cell:", _
            Array(ChrW(10004) & "   Checkmark", ChrW(10006) & "   Cross", ChrW(955) & "   Lambda", _
                  ChrW(9888) & "   Warning", ChrW(8710) & "   Delta", ChrW(8721) & "   Sigma (total)"), choice) Then Exit Sub
    symbolName = Array("Checkmark", "Cross", "Lambda", "Warning", "Delta", "Sigma")(choice - 1)
    If Not modUndo.Remember(TITLE_TXT, selectedRange, modUndo.UW_CONTENT Or modUndo.UW_FONT Or modUndo.UW_ROWS) Then Exit Sub
    
    Select Case symbolName
        Case "Checkmark"
            symbColorIndex = 10
            symbFontSize = 14
            tempItem = ChrW(10004)
        Case "Cross"
            symbColorIndex = 3
            symbFontSize = 14
            tempItem = ChrW(10006)
        Case "Lambda"
            symbColorIndex = 10
            symbFontSize = 14
            tempItem = ChrW(955)
        Case "Warning"
            symbColorIndex = 3
            symbFontSize = 14
            tempItem = ChrW(9888)
        Case "Delta"
            symbColorIndex = 10
            symbFontSize = 14
            tempItem = ChrW(8710)
        Case "Sigma"
            symbColorIndex = 10
            symbFontSize = 14
            tempItem = ChrW(8721)
    End Select
    
    ' --------- LOOP PRESERVES EXISTING FORMATTING ---------
    Dim startPos As Long
    
    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    For Each cel In selectedRange.Cells
        If Not cel.HasFormula Then                    ' a symbol cannot be typed into a formula's result
        With cel
            ' Length of current text (unformatted text only)
            celLen = Len(.text)   ' or .Value2; .Text matches what's displayed
            
            ' Position where the new symbol should be inserted
            startPos = celLen + 1
            
            ' Append the symbol as a new character
            .Characters(Start:=startPos, Length:=1).text = tempItem
            
            ' Format ONLY the last character (the symbol)
            .Characters(Start:=startPos, Length:=1).Font.ColorIndex = symbColorIndex
            .Characters(Start:=startPos, Length:=1).Font.size = symbFontSize
        End With
        End If
    Next cel

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportError errNum, errTxt, TITLE_TXT
End Sub


' Shared by Formulas to Absolute Refs (the F4 effect) and Formulas to Relative Refs.
'
' ConvertFormula's 4th argument for absolute is True, exactly as it always was. True is not one of
' the XlReferenceType constants, but it is what this command has always passed and been tested with.
Private Sub ConvertReferences(ByVal title As String, ByVal toWhat As Variant)
    Dim rg As Range, formulaCells As Range, cell As Range
    Dim was As String, f As Variant
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, title) Then Exit Sub
    Set formulaCells = CellsOfType(rg, xlCellTypeFormulas)
    If formulaCells Is Nothing Then
        MsgBox "There are no formulas in the selection.", vbInformation, title
        Exit Sub
    End If
    If Not modUndo.Remember(title, formulaCells, modUndo.UW_CONTENT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    For Each cell In formulaCells.Cells
        If CanRewrite(cell) Then
            ' A formula ConvertFormula cannot handle skips that cell rather than abandoning the run.
            was = CStr(CellFormulas(cell))
            f = Empty
            On Error Resume Next
            f = Application.ConvertFormula(was, xlA1, xlA1, toWhat)
            On Error GoTo CleanExit
            If VarType(f) = vbString Then
                ' @ and # decide how a dynamic array behaves; never write a formula that lost or gained one.
                If CountOfChar(f, "@") = CountOfChar(was, "@") And CountOfChar(f, "#") = CountOfChar(was, "#") Then
                    If f <> was Then WriteFormulas cell, f
                End If
            End If
        End If
    Next cell

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportError errNum, errTxt, title
End Sub

Private Function CountOfChar(ByVal s As String, ByVal ch As String) As Long
    CountOfChar = Len(s) - Len(Replace(s, ch, ""))
End Function


Sub Change_Formula_Absolute(control As IRibbonControl)
    ConvertReferences "Formulas to Absolute Refs", True
End Sub

Sub Change_Formula_Relative(control As IRibbonControl)
    ConvertReferences "Formulas to Relative Refs", xlRelative
End Sub


Sub Switch_Landscape(control As IRibbonControl)
'Landscape orientation on every selected worksheet. See the page setup notes
'at the foot of this module for what changed here and why.
    ApplyPageOrientation xlLandscape, "Switch Landscape"
End Sub

Sub Switch_Portrait(control As IRibbonControl)
'Portrait orientation on every selected worksheet.
    ApplyPageOrientation xlPortrait, "Switch Portrait"
End Sub

Sub StandardPageSetup(control As IRibbonControl)
'The house page setup, applied to every selected worksheet.

    Const TITLE_TXT As String = "Std Page Setup"

    Dim sh As Object
    Dim errNum As Long
    Dim errTxt As String

    If ActiveWindow Is Nothing Then Exit Sub

    On Error GoTo CleanUp
    AppStateManager.FastModeOn

    For Each sh In ActiveWindow.SelectedSheets
        If TypeOf sh Is Worksheet Then
            With sh.PageSetup
                .LeftMargin = Application.InchesToPoints(0.25)
                .RightMargin = Application.InchesToPoints(0.25)
                .TopMargin = Application.InchesToPoints(0.75)
                .BottomMargin = Application.InchesToPoints(0.5)
                .HeaderMargin = Application.InchesToPoints(0.5)
                .FooterMargin = Application.InchesToPoints(0.25)
                .CenterHorizontally = True
                .CenterVertically = False
                .Orientation = xlPortrait
                .Zoom = False
                .PaperSize = xlPaperLetter
                .FitToPagesWide = 1
                .FitToPagesTall = 1
            End With
        End If
    Next sh

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    ReportError errNum, errTxt, TITLE_TXT
End Sub


Sub ClearFooters(control As IRibbonControl)
'Blanks all three footer zones on every selected worksheet.

    Const TITLE_TXT As String = "Clear Footers"

    Dim sh As Object
    Dim errNum As Long
    Dim errTxt As String

    If ActiveWindow Is Nothing Then Exit Sub

    On Error GoTo CleanUp
    AppStateManager.FastModeOn

    For Each sh In ActiveWindow.SelectedSheets
        If TypeOf sh Is Worksheet Then
            With sh.PageSetup
                .LeftFooter = ""
                .CenterFooter = ""
                .RightFooter = ""
            End With
        End If
    Next sh

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    ReportError errNum, errTxt, TITLE_TXT
End Sub

Sub UpdateLeftFooter(control As IRibbonControl)
'Full file path on the left, date and time on the right.

    Const TITLE_TXT As String = "Update Left Footer"

    Dim sh As Object
    Dim footerPath As String
    Dim errNum As Long
    Dim errTxt As String

    If ActiveWindow Is Nothing Then Exit Sub
    If ActiveWorkbook Is Nothing Then Exit Sub

    ' Read once, outside the loop. FullName is empty for a workbook that has
    ' never been saved, in which case the name is more use than nothing.
    footerPath = ActiveWorkbook.FullName
    If Len(footerPath) = 0 Then footerPath = ActiveWorkbook.name

    On Error GoTo CleanUp
    AppStateManager.FastModeOn

    For Each sh In ActiveWindow.SelectedSheets
        If TypeOf sh Is Worksheet Then
            With sh.PageSetup
                .LeftFooter = footerPath
                .RightFooter = "&D, &T"
            End With
        End If
    Next sh

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    ReportError errNum, errTxt, TITLE_TXT
End Sub

Sub UpdateRightFooter(control As IRibbonControl)
'Date and time on the left, full file path on the right.

    Const TITLE_TXT As String = "Update Right Footer"

    Dim sh As Object
    Dim footerPath As String
    Dim errNum As Long
    Dim errTxt As String

    If ActiveWindow Is Nothing Then Exit Sub
    If ActiveWorkbook Is Nothing Then Exit Sub

    footerPath = ActiveWorkbook.FullName
    If Len(footerPath) = 0 Then footerPath = ActiveWorkbook.name

    On Error GoTo CleanUp
    AppStateManager.FastModeOn

    For Each sh In ActiveWindow.SelectedSheets
        If TypeOf sh Is Worksheet Then
            With sh.PageSetup
                .LeftFooter = "&D, &T"
                .RightFooter = footerPath
            End With
        End If
    Next sh

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    ReportError errNum, errTxt, TITLE_TXT
End Sub

Sub CopySelectedWorksheetsToNewWorkbook(control As IRibbonControl)
'Copy selected worksheets to a new file and then remove all formulas

ActiveWorkbook.Windows(1).SelectedSheets.Copy

    Dim ws As Worksheet
    For Each ws In Worksheets
      With ws.UsedRange
        .value = .value
      End With
    Next ws


End Sub


Sub RemoveEmptyRows(control As IRibbonControl)
'Deletes every entirely blank ROW inside the current selection.
'
'Scope is the selection, which is what the ribbon supertip has always claimed.
'The previous version worked on ActiveSheet.UsedRange regardless of what was
'selected, mutated its own For counter, and raised a type mismatch the moment
'it met a cell holding an error value.

    Const TITLE_TXT As String = "Remove Empty Rows"

    Dim rg As Range
    Dim clipped As Range
    Dim unionRows As Range
    Dim i As Long
    Dim nRows As Long
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, True, TITLE_TXT) Then Exit Sub

    If rg.rows.count > 20000 Then
        Set clipped = Intersect(rg, rg.Worksheet.UsedRange)
        If clipped Is Nothing Then
            MsgBox "The selection holds no data, so there is nothing to remove.", _
                   vbInformation, TITLE_TXT
            Exit Sub
        End If
        Set rg = clipped
    End If

    For i = 1 To rg.rows.count
        If IsBlankRange(rg.rows(i)) Then
            If unionRows Is Nothing Then
                Set unionRows = rg.rows(i).EntireRow
            Else
                Set unionRows = Union(unionRows, rg.rows(i).EntireRow)
            End If
            nRows = nRows + 1
        End If
    Next i

    If nRows = 0 Then
        MsgBox "No completely blank rows were found in the selection.", _
               vbInformation, TITLE_TXT
        Exit Sub
    End If

    If Not ConfirmDestructive( _
        "Delete " & nRows & " entire row(s)?" & vbCrLf & vbCrLf & _
        "Rows are judged blank using the selected cells only, but the whole sheet " & _
        "row is removed -- anything outside the selection on them will also be lost." & _
        vbCrLf & vbCrLf & "This cannot be undone.", TITLE_TXT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    unionRows.Delete

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    If errNum <> 0 Then
        MsgBox "Could not finish removing blank rows." & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errTxt, vbExclamation, TITLE_TXT
    End If
End Sub

Sub replaceBlankWithZero(control As IRibbonControl)
'Puts a zero into every blank cell of the selection.
'
'The previous version opened with Selection.Value = Selection.Value, which
'silently converted every formula in the selection to a value before it did
'anything else. Nothing on the button said so.

    Const TITLE_TXT As String = "Replace Blanks with Zeros"

    Dim rg As Range
    Dim blanks As Range
    Dim textCells As Range
    Dim c As Range
    Dim n As Long
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, TITLE_TXT) Then Exit Sub

    Set blanks = CellsOfType(rg, xlCellTypeBlanks)
    Set textCells = CellsOfType(rg, xlCellTypeConstants, xlTextValues)
    If Not modUndo.Remember(TITLE_TXT, rg, modUndo.UW_CONTENT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn

    If Not blanks Is Nothing Then
        blanks.value = 0
        n = n + blanks.Cells.count
    End If

    ' The old macro also zeroed cells holding a single space, so keep that.
    If Not textCells Is Nothing Then
        For Each c In textCells.Cells
            If Len(Trim$(CStr(c.Value2))) = 0 Then
                c.value = 0
                n = n + 1
            End If
        Next c
    End If

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    If errNum <> 0 Then
        MsgBox "Could not finish." & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errTxt, vbExclamation, TITLE_TXT
    ElseIf n = 0 Then
        MsgBox "There are no blank cells in the selection.", vbInformation, TITLE_TXT
    End If
End Sub

Sub removeChar(control As IRibbonControl)
'Removes the given text from every cell in the selection.
'
'The previous version called Selection.Replace INSIDE a For Each over the
'selection, so the whole replace ran once per cell -- on a 10,000 cell
'selection that is 10,000 full passes.

    Const TITLE_TXT As String = "Remove Char(s)"

    Dim rg As Range
    Dim rc As String
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, TITLE_TXT) Then Exit Sub

    If Not modPrompts.AskText(TITLE_TXT, "Remove this from the selected cells:", "", rc, _
                              "One or more characters. Formulas that contain it change too.") Then Exit Sub
    If Len(rc) = 0 Then Exit Sub          ' nothing typed
    If Not modUndo.Remember(TITLE_TXT, rg, modUndo.UW_CONTENT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn

    rg.Replace What:=rc, Replacement:="", _
               LookAt:=xlPart, MatchCase:=False

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    If errNum <> 0 Then
        MsgBox "Could not finish." & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errTxt, vbExclamation, TITLE_TXT
    End If
End Sub


Sub RemoveSpaces(control As IRibbonControl)
'Trims the text cells in the selection: leading and trailing spaces removed AND runs of spaces
'inside the text collapsed to one.
    Const TITLE_TXT As String = "Trim Spaces"
    Dim n As Long

    If Not ConfirmProceed( _
        "Remove excess spaces from the text cells in the selection?" & vbCrLf & vbCrLf & _
        "Leading and trailing spaces are removed, and runs of spaces inside the " & _
        "text are reduced to a single space.", TITLE_TXT) Then Exit Sub
    n = ChangeText(TITLE_TXT, "trim")
    If n >= 0 Then MsgBox Format$(n, "#,##0") & " cell(s) changed.", vbInformation, TITLE_TXT
End Sub


Sub ClearExcessRowsAndColumns(control As IRibbonControl)
'Deletes every entirely blank ROW and COLUMN inside the current selection.
'
'Blankness is judged using the selected cells only, but the delete removes the
'whole sheet row / column -- so anything sitting outside the selection on those
'rows and columns goes too. That is what the confirmation is warning about.
'
'The previous version of this macro did something else entirely: it walked
'every worksheet in the workbook clearing formatting BEYOND the last used cell.
'That job is already covered by Tools > Shrink Excel File (ExcelShrinkFile).

    Const TITLE_TXT As String = "Remove Empty Rows and Cols"

    Dim rg As Range
    Dim clipped As Range
    Dim unionRows As Range
    Dim unionCols As Range
    Dim i As Long
    Dim nRows As Long
    Dim nCols As Long
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, True, TITLE_TXT) Then Exit Sub

    'A whole-column or whole-row selection would otherwise mean a million
    'CountA calls. Clip to the used range first -- everything outside it is
    'blank by definition, and deleting a million empty rows achieves nothing.
    If rg.rows.count > 20000 Or rg.Columns.count > 2000 Then
        Set clipped = Intersect(rg, rg.Worksheet.UsedRange)
        If clipped Is Nothing Then
            MsgBox "The selection holds no data, so there is nothing to remove.", _
                   vbInformation, TITLE_TXT
            Exit Sub
        End If
        Set rg = clipped
    End If

    'Pass one: collect only. Deleting as we go would shift every index that
    'has not been tested yet, which is what makes the naive version skip rows.
    For i = 1 To rg.rows.count
        If IsBlankRange(rg.rows(i)) Then
            If unionRows Is Nothing Then
                Set unionRows = rg.rows(i).EntireRow
            Else
                Set unionRows = Union(unionRows, rg.rows(i).EntireRow)
            End If
            nRows = nRows + 1
        End If
    Next i

    For i = 1 To rg.Columns.count
        If IsBlankRange(rg.Columns(i)) Then
            If unionCols Is Nothing Then
                Set unionCols = rg.Columns(i).EntireColumn
            Else
                Set unionCols = Union(unionCols, rg.Columns(i).EntireColumn)
            End If
            nCols = nCols + 1
        End If
    Next i

    If nRows = 0 And nCols = 0 Then
        MsgBox "No completely blank rows or columns were found in the selection.", _
               vbInformation, TITLE_TXT
        Exit Sub
    End If

    If Not ConfirmDestructive( _
        "Delete " & nRows & " entire row(s) and " & nCols & " entire column(s)?" & _
        vbCrLf & vbCrLf & _
        "Rows and columns are judged blank using the selected cells only, but the " & _
        "whole sheet row and column is removed -- anything outside the selection " & _
        "on them will also be lost." & vbCrLf & vbCrLf & _
        "This cannot be undone.", TITLE_TXT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn

    'One Delete call per set. Deleting a union in a single call is far faster
    'than looping, and avoids the shifting-index problem completely.
    If Not unionRows Is Nothing Then unionRows.Delete
    If Not unionCols Is Nothing Then unionCols.Delete

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    If errNum <> 0 Then
        MsgBox "Could not finish removing blank rows and columns." & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errTxt, vbExclamation, TITLE_TXT
    End If
End Sub




Public Sub FillBlankCellsWithValue(control As IRibbonControl)
    Const TITLE_TXT As String = "Fill Blanks with Value"
    Dim rg As Range, blankCells As Range
    Dim v As String, n As Double
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, TITLE_TXT) Then Exit Sub
    If Not modPrompts.AskText(TITLE_TXT, "Put this in the blank cells of the selection:", "", v, _
                              "Filled in as if you had typed it: 0 is a number, =A1 is a formula.") Then Exit Sub
    If Len(v) = 0 Then Exit Sub

    Set blankCells = CellsOfType(rg, xlCellTypeBlanks)
    ' Excel finds no blanks at all beyond the used part of the sheet; then every cell is blank.
    If blankCells Is Nothing Then If IsBlankRange(rg) Then Set blankCells = rg
    If blankCells Is Nothing Then
        MsgBox "There are no blank cells in the selection.", vbInformation, TITLE_TXT
        Exit Sub
    End If
    If blankCells.CountLarge > modUndo.UNDO_MAX_CELLS Then
        If Not modUndo.ConfirmWithoutUndo(TITLE_TXT, "it would fill " & Format$(blankCells.CountLarge, "#,##0") & " cells") Then Exit Sub
    ElseIf Not modUndo.Remember(TITLE_TXT, blankCells, modUndo.UW_CONTENT) Then
        Exit Sub
    End If

    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    blankCells.value = v
    n = blankCells.CountLarge

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    If errNum <> 0 Then
        ReportError errNum, errTxt, TITLE_TXT
    Else
        MsgBox Format$(n, "#,##0") & " blank cell(s) filled.", vbInformation, TITLE_TXT
    End If
End Sub

Public Sub AddPrefix(control As IRibbonControl)
    Const TITLE_TXT As String = "Add Prefix"
    Dim s As String

    If Not modPrompts.AskText(TITLE_TXT, "Add this to the start of each text cell:", "", s, "Numbers and formulas are left alone.") Then Exit Sub
    If Len(s) > 0 Then ChangeText TITLE_TXT, "addprefix", s
End Sub


Public Sub AddSuffix(control As IRibbonControl)
    Const TITLE_TXT As String = "Add Suffix"
    Dim s As String

    If Not modPrompts.AskText(TITLE_TXT, "Add this to the end of each text cell:", "", s, "Numbers and formulas are left alone.") Then Exit Sub
    If Len(s) > 0 Then ChangeText TITLE_TXT, "addsuffix", s
End Sub


Public Sub RemovePrefix(control As IRibbonControl)
    Const TITLE_TXT As String = "Remove Prefix"
    Dim s As String

    If Not modPrompts.AskText(TITLE_TXT, "Remove this from the start of each text cell:", "", s, "Numbers and formulas are left alone.") Then Exit Sub
    If Len(s) > 0 Then ChangeText TITLE_TXT, "cutprefix", s
End Sub

Public Sub RemoveSuffix(control As IRibbonControl)
    Const TITLE_TXT As String = "Remove Suffix"
    Dim s As String

    If Not modPrompts.AskText(TITLE_TXT, "Remove this from the end of each text cell:", "", s, "Numbers and formulas are left alone.") Then Exit Sub
    If Len(s) > 0 Then ChangeText TITLE_TXT, "cutsuffix", s
End Sub


Sub ConvertSentenceCase(control As IRibbonControl)
    ChangeText "Sentence Case", "sentence"
End Sub





Sub ConvertProperCase(control As IRibbonControl)
    ChangeText "Proper Case", "proper"
End Sub




Sub ConvertLowerCase(control As IRibbonControl)
    ChangeText "Lower Case", "lower"
End Sub



Sub ConvertUpperCase(control As IRibbonControl)
    ChangeText "Upper Case", "upper"
End Sub



Sub ToggleCase(control As IRibbonControl)
'Cycles the text in the selection: lower case > Sentence case > Proper Case > UPPER CASE.
'The first cell decides where in the cycle the selection is.

    Const TITLE_TXT As String = "Toggle Case"
    Dim rg As Range, s As String, op As String

    If Not GetSelectionRange(rg, False, TITLE_TXT) Then Exit Sub
    If VarType(rg.Cells(1, 1).Value2) = vbString Then s = rg.Cells(1, 1).Value2

    If s = LCase$(s) Then
        op = "sentence"
    ElseIf s = UCase$(s) Then
        op = "lower"
    ElseIf Left$(s, 1) = UCase$(Left$(s, 1)) And Mid$(s, 2) = LCase$(Mid$(s, 2)) Then
        op = "proper"
    Else
        op = "upper"
    End If
    ChangeText TITLE_TXT, op, , True
End Sub


' ----------------------------------------------------------------------------
'  Shared engine for Trim Spaces, the prefix and suffix commands and the case commands.
'
'  Works on typed text only: numbers and formulas are left alone (before 2.47 the case commands
'  replaced a formula that returns text with its result). Only cells whose text changes are
'  written. Returns how many changed, or -1 when it did not run.
'
'  Writing text to a cell is like typing it, so "00123" would become the number 123. Case and
'  added text never make a number, so those stay text whatever they look like. After trimming or
'  cutting, a plain number may become one (" 250 " is 250), but account codes stay text.
' ----------------------------------------------------------------------------
Private Function ChangeText(ByVal title As String, ByVal op As String, Optional ByVal arg As String, _
                            Optional ByVal isToggle As Boolean) As Long
    Dim rg As Range, textCells As Range, area As Range, cell As Range
    Dim v As Variant, was As String, s As String
    Dim r As Long, c As Long, n As Long
    Dim errNum As Long
    Dim errTxt As String

    ChangeText = -1
    If Not GetSelectionRange(rg, False, title) Then Exit Function
    Set textCells = CellsOfType(rg, xlCellTypeConstants, xlTextValues)
    If textCells Is Nothing Then
        MsgBox "There is no typed text in the selection.", vbInformation, title
        Exit Function
    End If
    If Not modUndo.Remember(title, textCells, modUndo.UW_CONTENT, isToggle) Then Exit Function

    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    For Each area In textCells.Areas
        v = CellGrid(area.Value2)
        For r = 1 To UBound(v, 1)
            For c = 1 To UBound(v, 2)
                If VarType(v(r, c)) = vbString Then
                    was = v(r, c)
                    s = was
                    Select Case op
                        Case "trim": s = CleanSpaces(was)
                        Case "upper": s = UCase$(was)
                        Case "lower": s = LCase$(was)
                        Case "proper": s = Application.WorksheetFunction.Proper(was)
                        Case "sentence": s = UCase$(Left$(was, 1)) & LCase$(Mid$(was, 2))
                        Case "addprefix": If Len(was) > 0 Then s = arg & was
                        Case "addsuffix": If Len(was) > 0 Then s = was & arg
                        Case "cutprefix": If Left$(was, Len(arg)) = arg Then s = Mid$(was, Len(arg) + 1)
                        Case "cutsuffix": If Right$(was, Len(arg)) = arg Then s = Left$(was, Len(was) - Len(arg))
                    End Select
                    If StrComp(s, was, vbBinaryCompare) <> 0 Then
                        Set cell = area.Cells(r, c)
                        If cell.NumberFormat <> "@" Then
                            Select Case op
                                Case "trim", "cutprefix", "cutsuffix": s = KeepAsText(s)
                                Case Else: If ReadsAsSomethingElse(s) Then s = "'" & s
                            End Select
                        End If
                        cell.value = s
                        n = n + 1
                    End If
                End If
            Next c
        Next r
    Next area

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    If errNum <> 0 Then
        ReportError errNum, errTxt, title
    Else
        ChangeText = n
    End If
End Function


Sub ShowStartupPath(control As IRibbonControl)

    Dim startupPath As String
    startupPath = Application.startupPath
    
    ' Show message
    MsgBox "Personal.xlsb is located at:" & vbCrLf & startupPath, vbInformation, "Startup Path"
    
    ' Copy to clipboard (no external dependency)
    On Error GoTo ClipboardFail
    
    With CreateObject("htmlfile")
        .parentWindow.clipboardData.setData "text", startupPath
    End With
    
    Exit Sub

ClipboardFail:
    MsgBox "Path copied failed, but location is shown above." & vbCrLf & _
           "Error: " & Err.description, vbExclamation

End Sub


Sub ShowAddInLocation(control As IRibbonControl)

    Dim addInsPath As String
    addInsPath = Application.UserLibraryPath
    
    ' Show message
    MsgBox "Excel Add-ins folder is located at:" & vbCrLf & addInsPath, _
           vbInformation, "Add-Ins Path"
    
    ' Copy to clipboard (htmlfile method)
    On Error GoTo ClipboardFail
    
    With CreateObject("htmlfile")
        .parentWindow.clipboardData.setData "text", addInsPath
    End With
    
    Exit Sub

ClipboardFail:
    MsgBox "Path copy failed, but location is shown above." & vbCrLf & _
           "Error: " & Err.description, vbExclamation

End Sub


Sub RemoveFormulasfromSelection(control As IRibbonControl)
'Replaces every formula in the selection with its current value.
    Const TITLE_TXT As String = "Remove Formulas from Selection"

    Dim rg As Range
    Dim cellsDone As Long
    Dim areasFailed As Long
    Dim why As String
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, TITLE_TXT) Then Exit Sub

    modUndo.StartUndo TITLE_TXT
    why = modUndo.AddToUndo(rg, modUndo.UW_CONTENT)
    If Not ConfirmDestructive( _
        "Replace every formula in the selected range with its current value?" & _
        vbCrLf & vbCrLf & modUndo.UndoHint(why), TITLE_TXT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    ConvertFormulasToValues rg, cellsDone, areasFailed

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportFormulaRemoval TITLE_TXT, cellsDone, areasFailed, vbNullString, errNum, errTxt
End Sub


Sub RemoveFormulasfromWorksheet(control As IRibbonControl)
'Replaces every formula on the active worksheet with its current value.
    Const TITLE_TXT As String = "Remove Formulas from Worksheet"

    Dim ws As Worksheet
    Dim cellsDone As Long
    Dim areasFailed As Long
    Dim why As String
    Dim errNum As Long
    Dim errTxt As String

    If ActiveWorkbook Is Nothing Then Exit Sub

    If Not TypeOf ActiveSheet Is Worksheet Then
        MsgBox "The active sheet is not a worksheet.", vbExclamation, TITLE_TXT
        Exit Sub
    End If
    Set ws = ActiveSheet

    If ws.ProtectContents Then
        MsgBox "'" & ws.name & "' is protected, so its formulas cannot be replaced.", _
               vbExclamation, TITLE_TXT
        Exit Sub
    End If

    modUndo.StartUndo TITLE_TXT
    why = modUndo.AddToUndo(ws.UsedRange, modUndo.UW_CONTENT)
    If Not ConfirmDestructive( _
        "Replace every formula on '" & ws.name & "' with its current value?" & _
        vbCrLf & vbCrLf & modUndo.UndoHint(why), TITLE_TXT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    ConvertFormulasToValues ws.UsedRange, cellsDone, areasFailed

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportFormulaRemoval TITLE_TXT, cellsDone, areasFailed, vbNullString, errNum, errTxt
End Sub

Sub RemoveFormulasfromWorkbook(control As IRibbonControl)
'Replaces every formula in the active workbook with its current value.
    Const TITLE_TXT As String = "Remove Formulas from Workbook"

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim cellsDone As Long
    Dim areasFailed As Long
    Dim skipped As String
    Dim why As String
    Dim errNum As Long
    Dim errTxt As String

    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook

    modUndo.StartUndo TITLE_TXT
    For Each ws In wb.Worksheets
        If Not ws.ProtectContents And Len(why) = 0 Then why = modUndo.AddToUndo(ws.UsedRange, modUndo.UW_CONTENT)
    Next ws
    If Not ConfirmDestructive( _
        "Replace every formula in '" & wb.name & "' with its current value?" & _
        vbCrLf & vbCrLf & _
        "Every worksheet in the workbook is affected. " & modUndo.UndoHint(why), _
        TITLE_TXT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn

    For Each ws In wb.Worksheets
        If ws.ProtectContents Then
            skipped = skipped & vbCrLf & "    " & ws.name
        Else
            ConvertFormulasToValues ws.UsedRange, cellsDone, areasFailed
        End If
    Next ws

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportFormulaRemoval TITLE_TXT, cellsDone, areasFailed, skipped, errNum, errTxt
End Sub


Private Sub ApplyRowHeight(ByVal target As Range, ByVal rowHeight As Double)
    If target Is Nothing Then Exit Sub
    target.rowHeight = rowHeight
End Sub

Private Sub ApplyColumnWidth(ByVal target As Range, ByVal colWidth As Double)
    If target Is Nothing Then Exit Sub
    target.ColumnWidth = colWidth
End Sub


Sub SetRowHeights(control As IRibbonControl)

    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a valid range.", vbExclamation
        Exit Sub
    End If

    If Not modUndo.Remember("Set Row Heights", Selection, modUndo.UW_ROWS) Then Exit Sub
    ApplyRowHeight Selection, DEFAULT_ROW_HEIGHT
    modUndo.Offer

End Sub

Sub SetColumnWidths(control As IRibbonControl)

    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a valid range.", vbExclamation
        Exit Sub
    End If

    If Not modUndo.Remember("Set Column Widths", Selection, modUndo.UW_COLS) Then Exit Sub
    ApplyColumnWidth Selection, DEFAULT_COLUMN_WIDTH
    modUndo.Offer

End Sub


Sub SetRowHeightsWorksheet(control As IRibbonControl)
    Dim ws As Worksheet
    Set ws = ActiveSheet

    If ws.UsedRange Is Nothing Then Exit Sub

    If Not modUndo.Remember("Set Row Heights", ws.UsedRange, modUndo.UW_ROWS) Then Exit Sub
    ApplyRowHeight ws.UsedRange, DEFAULT_ROW_HEIGHT
    modUndo.Offer

End Sub


Sub SetColumnWidthsWorksheet(control As IRibbonControl)
    Dim ws As Worksheet

    Set ws = ActiveSheet

    If ws.UsedRange Is Nothing Then Exit Sub

    If Not modUndo.Remember("Set Column Widths", ws.UsedRange, modUndo.UW_COLS) Then Exit Sub
    ApplyColumnWidth ws.UsedRange, DEFAULT_COLUMN_WIDTH
    modUndo.Offer

End Sub


Sub ListFormulaToLeft(control As IRibbonControl)
'Writes a live "<--- =formula" listing of the cell immediately to the left.
    Const TITLE_TXT As String = "List Formula To Left"

    Dim c As Range

    If TypeName(Application.Selection) <> "Range" Then
        MsgBox "Please select a cell first.", vbExclamation, TITLE_TXT
        Exit Sub
    End If

    Set c = ActiveCell

    If c.Column = 1 Then
        MsgBox "No cell exists to the left.", vbExclamation, TITLE_TXT
        Exit Sub
    End If

    If Not modUndo.Remember(TITLE_TXT, c, modUndo.UW_CONTENT) Then Exit Sub
    On Error GoTo ErrHandler

    If WriteFormulaListing(c) Then
        modUndo.Offer
    Else
        MsgBox "The cell to the left holds no formula, so there is nothing to list.", _
               vbInformation, TITLE_TXT
    End If
    Exit Sub

ErrHandler:
    MsgBox "Unable to retrieve formula text from the cell to the left." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, vbExclamation, TITLE_TXT
End Sub

Sub ListFormulaToLeftSelection(control As IRibbonControl)
'Same listing, applied to every cell in the selection.
    Const TITLE_TXT As String = "List Formula To Left"

    Dim rg As Range
    Dim c As Range
    Dim n As Long
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, TITLE_TXT) Then Exit Sub

    If Not modUndo.Remember(TITLE_TXT, rg, modUndo.UW_CONTENT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn

    For Each c In rg.Cells
        If c.Column > 1 Then
            If WriteFormulaListing(c) Then n = n + 1
        End If
    Next c

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    If errNum <> 0 Then
        MsgBox "An error occurred while processing the selection." & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errTxt, vbExclamation, TITLE_TXT
    ElseIf n = 0 Then
        MsgBox "None of the cells immediately to the left hold a formula, " & _
               "so nothing was listed.", vbInformation, TITLE_TXT
    End If
End Sub




Sub CenterAcrossSelectionCode(control As IRibbonControl)

    Dim rng As Range

    ' Validate selection
    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a valid range.", vbExclamation
        Exit Sub
    End If

    Set rng = Selection

    ' Apply alignment
    If Not modUndo.Remember("Center Across Selection", rng, modUndo.UW_ALIGN) Then Exit Sub
    rng.HorizontalAlignment = xlCenterAcrossSelection
    modUndo.Offer

End Sub



Sub DeleteCustomStyles_Workbook(control As IRibbonControl)

    Dim wb As Workbook
    Dim xStyle As Style
    Dim stylesToDelete As Collection
    Dim styleName As Variant
    Dim deleteCount As Long

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub

    Set stylesToDelete = New Collection

    ' Collect custom styles first (avoid modifying collection during loop)
    For Each xStyle In wb.Styles
        If Not xStyle.BuiltIn Then
            stylesToDelete.Add xStyle.name
        End If
    Next xStyle

    If stylesToDelete.count = 0 Then
        MsgBox "This workbook has no custom styles.", vbInformation, "Delete Custom Styles"
        Exit Sub
    End If
    If Not ConfirmDestructive("Delete " & stylesToDelete.count & " custom style(s) from '" & wb.name & "'?" & vbCrLf & vbCrLf & _
                              "Cells that use them go back to the Normal style. This cannot be undone.", "Delete Custom Styles") Then Exit Sub

    On Error Resume Next  ' Some styles may fail if in use

    ' Delete collected styles
    For Each styleName In stylesToDelete
        wb.Styles(styleName).Delete
        If Err.Number = 0 Then deleteCount = deleteCount + 1
        Err.Clear
    Next styleName

    On Error GoTo 0

    MsgBox deleteCount & " custom styles deleted.", vbInformation, "Cleanup Complete"

End Sub



Sub SpeakCellContents(control As IRibbonControl)

    Dim rng As Range

    ' Validate selection
    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a valid range.", vbExclamation
        Exit Sub
    End If

    Set rng = Selection

    On Error GoTo ErrHandler

    ' Speak selected cells
    rng.Speak

    Exit Sub

ErrHandler:
    MsgBox "Text-to-speech is unavailable or failed: " & Err.description, vbExclamation

End Sub


Sub RemoveSameSheetReferences(control As IRibbonControl)
'Strips "SheetName!" prefixes from formulas on the active sheet, where the
'reference points at the sheet the formula already lives on.
'
'Before 2.47 this was a plain find and replace, so on a sheet named Data it also cut the end off
'OldData!A1. Now the name must stand by itself.

    Const TITLE_TXT As String = "Remove Same Sheet Refs"

    Dim ws As Worksheet, formulaCells As Range, c As Range
    Dim was As String, f As String, n As Long
    Dim errNum As Long
    Dim errTxt As String

    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set ws = ActiveSheet
    Set formulaCells = CellsOfType(ws.UsedRange, xlCellTypeFormulas)
    If formulaCells Is Nothing Then
        MsgBox "There are no formulas on this sheet.", vbInformation, TITLE_TXT
        Exit Sub
    End If
    If Not modUndo.Remember(TITLE_TXT, formulaCells, modUndo.UW_CONTENT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn
    For Each c In formulaCells.Cells
        was = CStr(CellFormulas(c))
        f = CutSheetName(CutSheetName(was, "'" & Replace(ws.name, "'", "''") & "'!"), ws.name & "!")
        If f <> was Then
            If CanRewrite(c) Then
                WriteFormulas c, f
                n = n + 1
            End If
        End If
    Next c

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    ReportError errNum, errTxt, TITLE_TXT
    If errNum = 0 And n = 0 Then MsgBox "No formula refers to this sheet by name.", vbInformation, TITLE_TXT
End Sub

' f without the prefix, wherever the prefix is a whole sheet name: not the end of a longer name,
' of a [Book]Sheet reference or of a Jan:Dec range of sheets, and not inside quoted text.
Private Function CutSheetName(ByVal f As String, ByVal prefix As String) As String
    Dim i As Long, before As String, quoted As Boolean
    i = 1
    Do While i <= Len(f)
        If Mid$(f, i, 1) = """" Then quoted = Not quoted
        If Not quoted And StrComp(Mid$(f, i, Len(prefix)), prefix, vbTextCompare) = 0 Then
            before = ""
            If i > 1 Then before = Mid$(f, i - 1, 1)
            If Not (before Like "[A-Za-z0-9_.':]" Or before = "]" Or AscW(before & " ") > 127) Then
                f = Left$(f, i - 1) & Mid$(f, i + Len(prefix))
                i = i - 1                             ' look again at the same place
            End If
        End If
        i = i + 1
    Loop
    CutSheetName = f
End Function


Sub ExcelShrinkFile(control As IRibbonControl)
    Dim errNum As Long
    Dim errTxt As String

    Dim ws As Worksheet
    Dim lastRow As Long, lastCol As Long
    Dim fCell As Range
    Dim shp As Shape
    Dim shpLastRow As Long, shpLastCol As Long
    
    If ActiveWorkbook Is Nothing Then Exit Sub

    ' This used to walk ThisWorkbook -- the ADD-IN itself, not the file on
    ' screen. The button says "deletes unnecessary elements in the current
    ' Excel workbook", so it now does that. Because it deletes rows and
    ' columns in the user's own file, it asks first.
    If Not ConfirmDestructive( _
        "Delete all unused rows and columns from every sheet in '" & _
        ActiveWorkbook.name & "'?" & vbCrLf & vbCrLf & _
        "This resets each sheet's used range so the file saves smaller. " & _
        "It cannot be undone.", "Shrink Excel File") Then Exit Sub

    On Error GoTo CleanUp
    AppStateManager.FastModeOn
    ' FastModeOff restores whatever DisplayAlerts was before.
    Application.DisplayAlerts = False

    For Each ws In ActiveWorkbook.Worksheets
        With ws
            
            lastRow = 0
            lastCol = 0
            
            '--- Find last used cell (formulas + values)
            Set fCell = .Cells.Find(What:="*", LookIn:=xlFormulas, _
                                   SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
            If Not fCell Is Nothing Then lastRow = fCell.Row
            
            Set fCell = .Cells.Find(What:="*", LookIn:=xlFormulas, _
                                   SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
            If Not fCell Is Nothing Then lastCol = fCell.Column
            
            Set fCell = .Cells.Find(What:="*", LookIn:=xlValues, _
                                   SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
            If Not fCell Is Nothing Then lastRow = Application.Max(lastRow, fCell.Row)
            
            Set fCell = .Cells.Find(What:="*", LookIn:=xlValues, _
                                   SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
            If Not fCell Is Nothing Then lastCol = Application.Max(lastCol, fCell.Column)

            '--- Adjust for shapes extending range
            For Each shp In .shapes
                On Error Resume Next
                shpLastRow = shp.BottomRightCell.Row
                shpLastCol = shp.BottomRightCell.Column
                ' Not On Error GoTo 0: that switched the whole procedure's
                ' handler off from the first shape onwards.
                On Error GoTo CleanUp
                
                lastRow = Application.Max(lastRow, shpLastRow)
                lastCol = Application.Max(lastCol, shpLastCol)
            Next shp

            '--- Prevent full sheet wipe
            If lastRow = 0 Then lastRow = 1
            If lastCol = 0 Then lastCol = 1

            '--- Delete unused columns
            If lastCol < .Columns.count Then
                .Range(.Cells(1, lastCol + 1), .Cells(1, .Columns.count)).EntireColumn.Delete
            End If

            '--- Delete unused rows
            If lastRow < .rows.count Then
                .Range(.Cells(lastRow + 1, 1), .Cells(.rows.count, 1)).EntireRow.Delete
            End If

        End With
    Next ws

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    ReportError errNum, errTxt, "Shrink Excel File"

End Sub


' ----------------------------------------------------------------------------
'  Shared by ListFormulaToLeft and ListFormulaToLeftSelection.
'
'  Returns True when a listing was written.
'
'  Two things here are load bearing:
'
'   * .Formula, not .FormulaR1C1. The old version wrote "=""<--- "" &
'     FORMULATEXT(RC[-1])" through .FormulaR1C1. If the target cell carried a
'     Text number format Excel stored that string LITERALLY instead of parsing
'     it, and the R1C1 wording is what ended up on screen. Writing an A1
'     address through .Formula is what guarantees A1 style.
'
'   * The Text-format reset. Without it the same literal-string trap applies to
'     the new formula too.
'
'  Cells whose left neighbour holds no formula are left untouched rather than
'  filled with #N/A, which is all FORMULATEXT can return for a constant.
' ----------------------------------------------------------------------------
Private Function WriteFormulaListing(ByVal c As Range) As Boolean
    Dim srcCell As Range

    Set srcCell = c.offset(0, -1)
    If Not srcCell.HasFormula Then Exit Function

    If c.NumberFormat = "@" Then c.NumberFormat = "General"

    c.formula = "=""<--- "" & FORMULATEXT(" & srcCell.Address(False, False) & ")"
    WriteFormulaListing = True
End Function


' ----------------------------------------------------------------------------
'  Shared close-out for the three Remove Formulas commands.
'
'  errNum / errTxt are captured by the caller at its CleanExit label BEFORE
'  FastModeOff runs. Reading Err in here instead would be reading it after two
'  further procedure calls, which is exactly the sort of thing that works until
'  one day it does not.
' ----------------------------------------------------------------------------
Private Sub ReportFormulaRemoval(ByVal title As String, _
                                 ByVal cellsDone As Long, _
                                 ByVal areasFailed As Long, _
                                 ByVal skipped As String, _
                                 ByVal errNum As Long, _
                                 ByVal errTxt As String)
    Dim msg As String

    If errNum <> 0 Then
        MsgBox "Could not finish removing formulas." & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errTxt, vbExclamation, title
        Exit Sub
    End If

    If cellsDone = 0 And areasFailed = 0 And Len(skipped) = 0 Then
        MsgBox "No formulas were found.", vbInformation, title
        Exit Sub
    End If

    msg = Format$(cellsDone, "#,##0") & " formula cell(s) replaced with values."

    If areasFailed > 0 Then
        msg = msg & vbCrLf & vbCrLf & _
              areasFailed & " block(s) were left alone. That normally means a " & _
              "multi-cell array formula, which Excel will not let you change a " & _
              "part of at a time."
    End If

    If Len(skipped) > 0 Then
        msg = msg & vbCrLf & vbCrLf & "Protected worksheets skipped:" & skipped
    End If

    MsgBox msg, vbInformation, title
End Sub


' ----------------------------------------------------------------------------
'  Shared engine for the Wrap with ... commands.
'
'  Wraps the formula in every formula cell of the selection, skipping cells
'  that already start with skipIfStartsWith so running the tool twice does not
'  double up.
'
'  The six wrap / sign macros used to end with a hard
'  Application.Calculation = xlCalculationAutomatic, which yanked anyone
'  working in manual calc back to automatic, and none of them had an error
'  handler -- an error mid-loop left calculation stuck on manual for the rest
'  of the session. AppStateManager captures and restores the real prior state.
' ----------------------------------------------------------------------------
Private Sub WrapSelectionFormulas(ByVal title As String, _
                                  ByVal wrapPrefix As String, _
                                  ByVal wrapSuffix As String, _
                                  ByVal skipIfStartsWith As String)
    Dim rg As Range
    Dim formulaCells As Range
    Dim c As Range
    Dim f As String
    Dim n As Long
    Dim skipped As Long
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, title) Then Exit Sub
    Set formulaCells = CellsOfType(rg, xlCellTypeFormulas)
    If formulaCells Is Nothing Then
        MsgBox "There are no formulas in the selection.", vbInformation, title
        Exit Sub
    End If
    If Not modUndo.Remember(title, formulaCells, modUndo.UW_CONTENT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn

    For Each c In formulaCells.Cells
        f = CStr(CellFormulas(c))
        If Left$(f, Len(skipIfStartsWith)) <> skipIfStartsWith And Not IsSpilledCell(c) Then
            If CanRewrite(c) Then
                ' Mid$(.., 2) drops the leading "=" of the existing formula.
                WriteFormulas c, wrapPrefix & Mid$(f, 2) & wrapSuffix
                n = n + 1
            Else
                skipped = skipped + 1
            End If
        End If
    Next c

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    If errNum <> 0 Then
        MsgBox "Could not finish wrapping the selected formulas." & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errTxt, vbExclamation, title
    ElseIf skipped > 0 Then
        MsgBox skipped & " cell(s) belong to an old-style {array} formula, which cannot be changed cell by cell. " & _
               "They were left alone.", vbInformation, title
    ElseIf n = 0 Then
        MsgBox "No formulas in the selection needed wrapping.", vbInformation, title
    End If
End Sub

' ----------------------------------------------------------------------------
'  Shared engine for Change Sign of Inputs and Remove Negative Signs.
'
'  Only non-formula numeric cells are touched, which is what both prompts have
'  always promised. Remove Negative Signs used to open with
'  Selection.Value = Selection.Value, silently destroying every formula in the
'  selection before it started.
' ----------------------------------------------------------------------------
Private Sub ApplySignToInputCells(ByVal title As String, ByVal makeAbsolute As Boolean)
    Dim rg As Range
    Dim c As Range
    Dim n As Long
    Dim errNum As Long
    Dim errTxt As String

    If Not GetSelectionRange(rg, False, title) Then Exit Sub

    Set rg = CellsOfType(rg, xlCellTypeConstants)
    If rg Is Nothing Then
        MsgBox "No numeric input cells were found in the selection.", vbInformation, title
        Exit Sub
    End If
    If Not modUndo.Remember(title, rg, modUndo.UW_CONTENT) Then Exit Sub

    On Error GoTo CleanExit
    AppStateManager.FastModeOn

    For Each c In rg.Cells
        If Not c.HasFormula Then
            If Not IsEmpty(c.Value2) Then
                ' Numbers only. Text such as an account code 00123 passes IsNumeric, and used to be
                ' turned into the number -123.
                If VarType(c.Value2) = vbDouble Then
                    If makeAbsolute Then
                        c.Value2 = Abs(c.Value2)
                    Else
                        c.Value2 = c.Value2 * -1
                    End If
                    n = n + 1
                End If
            End If
        End If
    Next c

CleanExit:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    modUndo.Offer
    If errNum <> 0 Then
        MsgBox "Could not finish." & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errTxt, vbExclamation, title
    ElseIf n = 0 Then
        MsgBox "No numeric input cells were found in the selection.", vbInformation, title
    End If
End Sub


' ============================================================================
'  Page setup helpers
'
'  Three things changed across all six page-setup macros:
'
'  1. xSheet.Select is gone. Selecting a sheet individually BREAKS a multi-sheet
'     group -- so a macro whose entire purpose is "apply this to every selected
'     sheet" was destroying the selection it was working from, leaving only the
'     last sheet selected. PageSetup can be written without selecting anything,
'     so the grouping now survives and there is no screen flicker.
'
'  2. Application.PrintCommunication = False is deliberately NOT used here,
'     although it is the usual advice for making PageSetup faster. Measured on
'     this add-in it silently DROPS writes: with it off, clearing the three
'     footer zones left all three exactly as they were and raised no error, and
'     writing " " to all three applied only the last one. A single property per
'     sheet survived reliably, several did not. A page-setup macro that quietly
'     does nothing is far worse than a slow one.
'
'  3. These four lines are gone from Switch Portrait, Switch Landscape and
'     Std Page Setup:
'
'         With Application
'             .Calculation = xlAutomatic
'             .MaxChange = 0.001
'         End With
'         ActiveWorkbook.PrecisionAsDisplayed = False
'
'     They were macro-recorder leftovers. A button labelled "Switch Portrait"
'     has no business forcing a workbook back to automatic calculation, nor
'     touching Precision As Displayed, which is a data-affecting setting.
' ============================================================================

' Shared by Switch Portrait and Switch Landscape.
Private Sub ApplyPageOrientation(ByVal newOrientation As XlPageOrientation, _
                                 ByVal title As String)
    Dim sh As Object
    Dim errNum As Long
    Dim errTxt As String

    If ActiveWindow Is Nothing Then Exit Sub

    On Error GoTo CleanUp
    AppStateManager.FastModeOn

    For Each sh In ActiveWindow.SelectedSheets
        If TypeOf sh Is Worksheet Then sh.PageSetup.Orientation = newOrientation
    Next sh

CleanUp:
    errNum = Err.Number
    errTxt = Err.description
    AppStateManager.FastModeOff
    ReportError errNum, errTxt, title
End Sub
