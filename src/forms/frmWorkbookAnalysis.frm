VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWorkbookAnalysis
   Caption         =   "Workbook Analysis"
   ClientHeight    =   9000
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   15000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmWorkbookAnalysis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  Workbook Analysis window. Shown modeless, so cells can be looked at and fixed
'  while the lists stay open. The scan is in modWorkbookAnalysis; this form only
'  shows it. Ticking worksheets does not scan again: it changes what is added up.
' ----------------------------------------------------------------------------
Private Const MAX_SHOWN As Long = 5000              ' rows shown here; the export has them all

Private WithEvents lstSheets As MSForms.ListBox
Attribute lstSheets.VB_VarHelpID = -1
Private WithEvents lstItems As MSForms.ListBox
Attribute lstItems.VB_VarHelpID = -1
Private WithEvents lstRows As MSForms.ListBox
Attribute lstRows.VB_VarHelpID = -1
Private WithEvents cmdEscape As MSForms.CommandButton
Attribute cmdEscape.VB_VarHelpID = -1
Private lblBook As MSForms.label
Private lblItem As MSForms.label
Private lblStatus As MSForms.label
Private lblDetail As MSForms.label
Private mHeads(0 To 4) As MSForms.label
Private mButtons As Collection
Private mIds() As Long                              ' item shown on each line of lstItems (0 = a heading)
Private mBusy As Boolean                            ' set while the form itself changes the lists
Private mStarted As Boolean

Private Sub UserForm_Initialize()
    Dim i As Long, heads As Variant
    mBusy = True                                    ' setting up a list raises its Change event, before the others exist
    Me.caption = "Workbook Analysis"
    Me.width = 960
    Me.Height = 588
    modModernUI.StyleForm Me
    Set mButtons = New Collection

    Set lblBook = modModernUI.AddLabel(Me, "lblBook", "", 12, 10, 680, 18, False, True, 11)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "again", "Analyze again", 704, 8, 96, 24)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "export", "Export to Excel", 808, 8, 128, 24, True)

    modModernUI.AddLabel Me, "lblS", "Worksheets to show", 12, 40, 130, 14, False, True
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "all", "All", 152, 36, 44, 18)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "active", "This one", 200, 36, 60, 18)
    Set lstSheets = modModernUI.AddList(Me, "lstSheets", 12, 58, 248, 112)
    lstSheets.MultiSelect = 1                       ' fmMultiSelectMulti
    lstSheets.ListStyle = 1                         ' fmListStyleOption: tick boxes

    modModernUI.AddLabel Me, "lblI", "Items", 12, 178, 200, 14, False, True
    Set lstItems = modModernUI.AddList(Me, "lstItems", 12, 194, 248, 324)
    lstItems.ColumnCount = 2
    lstItems.ColumnWidths = "168 pt;58 pt"

    Set lblItem = modModernUI.AddLabel(Me, "lblItem", "", 272, 40, 664, 30)
    heads = Array("Worksheet", "Cell or name", "Formula", "Value", "Note")
    For i = 0 To 4
        Set mHeads(i) = modModernUI.AddLabel(Me, "lblH" & i, CStr(heads(i)), 276, 74, 100, 14, True, True)
    Next i
    Set lstRows = modModernUI.AddList(Me, "lstRows", 272, 90, 664, 380)
    lstRows.ColumnCount = 5
    ' Without this a list resizes itself to whole lines each time it is filled, and grows over its neighbours.
    lstSheets.IntegralHeight = False: lstItems.IntegralHeight = False: lstRows.IntegralHeight = False
    lstSheets.Height = 112: lstItems.Height = 324: lstRows.Height = 380
    Set lblDetail = modModernUI.AddLabel(Me, "lblDetail", "", 272, 474, 664, 44, True)

    Set lblStatus = modModernUI.AddLabel(Me, "lblStatus", "", 12, 526, 840, 28, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "close", "Close", 860, 524, 76, 24)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
    mBusy = False
End Sub

Private Sub UserForm_Activate()
    If mStarted Then Exit Sub                       ' Activate fires every time the window gets the focus
    mStarted = True
    RunAnalysis
End Sub

' The ribbon button was clicked while this window was open (UI_ShowWorkbookAnalysis).
Public Sub SayAlreadyOpen()
    lblStatus.caption = "Already open.  Use Analyze again to read the workbook again after changes."
End Sub

' Called by the flat buttons (clsFlatButton).
Public Sub OnFlatButton(ByVal key As String)
    Select Case key
        Case "again": RunAnalysis
        Case "export": DoExport
        Case "all": TickSheets ""
        Case "active": TickSheets ActiveSheetName()
        Case "close": Unload Me
    End Select
End Sub

Public Sub RunAnalysis()
    Dim t As Double, names As Variant, i As Long, state As Long
    On Error GoTo Failed
    If ActiveWorkbook Is Nothing Then lblStatus.caption = "Open a workbook first.": Exit Sub
    lblStatus.caption = "Reading " & ActiveWorkbook.name & " ..."
    Me.Repaint
    Application.cursor = xlWait
    t = Timer
    modWorkbookAnalysis.Analyze ActiveWorkbook
    mBusy = True
    lblBook.caption = modWorkbookAnalysis.BookName()
    names = modWorkbookAnalysis.SheetNames()
    lstSheets.Clear
    For i = 1 To UBound(names)
        state = modWorkbookAnalysis.SheetState(i)
        lstSheets.AddItem names(i) & IIf(state = xlSheetVisible, "", IIf(state = xlSheetHidden, "  (hidden)", "  (very hidden)"))
        lstSheets.Selected(i - 1) = True
    Next i
    mBusy = False
    ShowCounts
    lblStatus.caption = "Read in " & Format$(Timer - t, "0.0") & " s.  " & TieOutText() & _
                        "  Double-click a row to go to the cell."
    Application.cursor = xlDefault
    Exit Sub
Failed:
    mBusy = False
    Application.cursor = xlDefault
    lstItems.Clear: lstRows.Clear: lstSheets.Clear
    lblStatus.caption = "The analysis stopped: " & Err.description
End Sub

Private Function TieOutText() As String
    Dim a As Variant, i As Long, bad As Long
    a = modWorkbookAnalysis.Reconciliation()
    For i = 1 To UBound(a, 1)
        If a(i, 4) <> 0 Then bad = bad + 1
    Next i
    TieOutText = IIf(bad = 0, "All " & UBound(a, 1) & " tie-out checks agree.", _
                     bad & " TIE-OUT CHECK(S) DO NOT AGREE - see Checks in the exported report.")
End Function

' Fills the item list with the counts for the ticked worksheets, keeping the chosen item.
Private Sub ShowCounts()
    Dim keep As Long, pos As Long, id As Long, grp As String, n As Long, pick As Long
    keep = CurrentItem()
    mBusy = True
    lstItems.Clear
    ReDim mIds(0 To modWorkbookAnalysis.ITEM_COUNT * 2)
    pos = 1
    id = modWorkbookAnalysis.ItemOrder(pos)
    pick = 1
    Do While id > 0
        If modWorkbookAnalysis.ItemGroup(id) <> grp Then
            grp = modWorkbookAnalysis.ItemGroup(id)
            lstItems.AddItem UCase$(grp)
            mIds(n) = 0
            n = n + 1
        End If
        lstItems.AddItem "   " & modWorkbookAnalysis.ItemTitle(id)
        lstItems.List(n, 1) = Format$(modWorkbookAnalysis.CountOf(id), "#,##0")
        mIds(n) = id
        If id = keep Then pick = n
        n = n + 1
        pos = pos + 1
        id = modWorkbookAnalysis.ItemOrder(pos)
    Loop
    lstItems.ListIndex = pick
    mBusy = False
    ShowRows
End Sub

Private Function CurrentItem() As Long
    If lstItems.ListIndex >= 0 Then CurrentItem = mIds(lstItems.ListIndex)
End Function

Private Sub ShowRows()
    Dim id As Long, rows As Variant, n As Double, more As String
    lstRows.Clear
    lblDetail.caption = ""
    id = CurrentItem()
    If id = 0 Then lblItem.caption = "": Exit Sub
    SetColumns id
    n = modWorkbookAnalysis.CountOf(id)
    rows = modWorkbookAnalysis.ItemRows(id, MAX_SHOWN)
    If IsArray(rows) Then
        lstRows.List = rows
        If UBound(rows, 1) = MAX_SHOWN Then more = "  Showing the first " & Format$(MAX_SHOWN, "#,##0") & "; Export lists more."
    ElseIf modWorkbookAnalysis.CountOnly(id) Then
        more = "  Counted, not listed."
    End If
    lblItem.caption = modWorkbookAnalysis.ItemTitle(id) & ": " & Format$(n, "#,##0") & ".  " & _
                      modWorkbookAnalysis.ItemHelp(id) & more & vbLf & modWorkbookAnalysis.ScopeText()
End Sub

' Column widths (points) to suit the item: warnings are only text; names, links and sheets have no formula.
Private Sub SetColumns(ByVal id As Long)
    Dim w As Variant, i As Long, x As Single, s As String
    Select Case id
        Case modWorkbookAnalysis.C_WARNINGS
            w = Array(0, 0, 0, 0, 640)
        Case modWorkbookAnalysis.C_NAMES, modWorkbookAnalysis.C_NAMEERR, modWorkbookAnalysis.C_LINKS, _
             modWorkbookAnalysis.C_CONNECTIONS, modWorkbookAnalysis.C_VISIBLE, modWorkbookAnalysis.C_HIDDEN, _
             modWorkbookAnalysis.C_VERYHIDDEN, modWorkbookAnalysis.C_HIDDENRC
            w = Array(110, 170, 0, 0, 500)
        Case Else
            w = Array(100, 84, 200, 90, 400)
    End Select
    x = 276
    For i = 0 To 4
        s = s & IIf(i > 0, ";", "") & w(i) & " pt"
        mHeads(i).Left = x
        mHeads(i).visible = (w(i) > 0)
        x = x + w(i)
    Next i
    lstRows.ColumnWidths = s
End Sub

' "" ticks every worksheet; a name ticks only that one.
Private Sub TickSheets(ByVal only As String)
    Dim i As Long, names As Variant
    If Not modWorkbookAnalysis.IsReady() Then Exit Sub
    names = modWorkbookAnalysis.SheetNames()
    mBusy = True
    For i = 1 To UBound(names)
        lstSheets.Selected(i - 1) = (Len(only) = 0 Or names(i) = only)
    Next i
    mBusy = False
    lstSheets_Change
End Sub

Private Function ActiveSheetName() As String
    ActiveSheetName = ActiveSheet.name
    If ActiveWorkbook.name <> modWorkbookAnalysis.BookName() Then ActiveSheetName = ""
End Function

Private Sub lstSheets_Change()
    Dim i As Long
    If mBusy Or Not modWorkbookAnalysis.IsReady() Then Exit Sub
    For i = 0 To lstSheets.ListCount - 1
        modWorkbookAnalysis.SelectSheet i + 1, lstSheets.Selected(i)
    Next i
    ShowCounts
End Sub

Private Sub lstItems_Change()
    If Not mBusy Then ShowRows
End Sub

' The whole row, wrapped: long formulas do not fit in the list.
Private Sub lstRows_Change()
    Dim i As Long
    i = lstRows.ListIndex
    If i < 0 Then Exit Sub
    lblDetail.caption = Left$(lstRows.List(i, 1) & "   " & lstRows.List(i, 2) & "   " & lstRows.List(i, 4), 600)
End Sub

Private Sub lstRows_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim i As Long, sh As String, addr As String, ws As Worksheet
    i = lstRows.ListIndex
    If i < 0 Then Exit Sub
    sh = lstRows.List(i, 0): addr = lstRows.List(i, 1)
    If Len(sh) = 0 Then Exit Sub
    On Error GoTo Failed
    Set ws = Workbooks(modWorkbookAnalysis.BookName()).Worksheets(sh)
    If ws.visible <> xlSheetVisible Then
        lblStatus.caption = sh & " is a hidden sheet; unhide it to go to " & addr & "."
        Exit Sub
    End If
    If addr = sh Then addr = "A1"                   ' the list of sheets shows the name, not a cell
    Application.Goto ws.Range(addr), False
    lblStatus.caption = "At " & sh & "!" & addr & "."
    Exit Sub
Failed:
    lblStatus.caption = "Could not go to " & addr & " on " & sh & ". Has the workbook changed? Try Analyze again."
End Sub

Private Sub DoExport()
    Dim wb As Workbook
    On Error GoTo Failed
    If Not modWorkbookAnalysis.IsReady() Then Exit Sub
    lblStatus.caption = "Writing the report ..."
    Me.Repaint
    Set wb = modAnalysisReport.ExportAnalysis()
    lblStatus.caption = "The report is in a new workbook, " & wb.name & " (not saved yet)."
    Exit Sub
Failed:
    lblStatus.caption = "The report could not be written: " & Err.description
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub cmdEscape_Click()
    Unload Me
End Sub

' Here and not only in Terminate: the buttons point back at the form, so Terminate may never run.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    modWorkbookAnalysis.Release                     ' gives the memory back
End Sub

Private Sub UserForm_Terminate()
    Set mButtons = Nothing
End Sub
