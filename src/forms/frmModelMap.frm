VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmModelMap
   Caption         =   "Model Map"
   ClientHeight    =   8000
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   9000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmModelMap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  Model Map window: which worksheets, and where the map goes. The map is worked
'  out in modModelMap, written by modModelMapReport and painted by modModelMapPaint.
' ----------------------------------------------------------------------------
Private WithEvents optNew As MSForms.OptionButton
Attribute optNew.VB_VarHelpID = -1
Private WithEvents optPaint As MSForms.OptionButton
Attribute optPaint.VB_VarHelpID = -1
Private WithEvents cmdEscape As MSForms.CommandButton
Attribute cmdEscape.VB_VarHelpID = -1
Private lstSheets As MSForms.ListBox
Private chkFold As MSForms.CheckBox
Private chkLabels As MSForms.CheckBox
Private chkMarkers As MSForms.CheckBox
Private lblStatus As MSForms.label
Private mButtons As Collection
Private mBook As String

Private Sub UserForm_Initialize()
    Dim ws As Worksheet, i As Long
    mBook = ActiveWorkbook.name
    Me.caption = "Model Map"
    Me.width = 456
    Me.Height = 466
    modModernUI.StyleForm Me
    Set mButtons = New Collection

    modModernUI.AddLabel Me, "lblBook", mBook, 12, 10, 420, 18, False, True, 11
    modModernUI.AddLabel Me, "lblWhat", "Shows which formulas are copies of their neighbors and which have to be read, " & _
        "marks dynamic arrays with the range they fill, and lists what breaks the pattern.", 12, 30, 420, 28, True

    modModernUI.AddLabel Me, "lblS", "Worksheets to map", 12, 66, 130, 14, False, True
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "all", "All", 324, 62, 44, 18)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "active", "This one", 372, 62, 60, 18)
    Set lstSheets = modModernUI.AddList(Me, "lstSheets", 12, 84, 420, 130)
    lstSheets.MultiSelect = 1                       ' fmMultiSelectMulti
    lstSheets.ListStyle = 1                         ' fmListStyleOption: tick boxes
    lstSheets.IntegralHeight = False
    lstSheets.Height = 130
    For Each ws In ActiveWorkbook.Worksheets
        lstSheets.AddItem ws.name
        lstSheets.List(i, 0) = ws.name & IIf(ws.visible = xlSheetVisible, "", IIf(ws.visible = xlSheetHidden, "  (hidden)", "  (very hidden)"))
        lstSheets.Selected(i) = True
        i = i + 1
    Next ws

    modModernUI.AddLabel Me, "lblO", "Where to draw it", 12, 224, 200, 14, False, True
    Set optNew = modModernUI.AddOption(Me, "optNew", "In a new workbook (the model is not changed)", 12, 240, 400, "where")
    Set chkFold = modModernUI.AddCheck(Me, "chkFold", "Fold long runs of identical rows and columns", 30, 258, 380)
    Set chkLabels = modModernUI.AddCheck(Me, "chkLabels", "Show the model's text labels, to find your way", 30, 276, 380)
    Set optPaint = modModernUI.AddOption(Me, "optPaint", "Over the model, as colors that can be removed (best read-only or on a copy)", 12, 298, 420, "where")
    Set chkMarkers = modModernUI.AddCheck(Me, "chkMarkers", "Show markers in place of the values while painted", 30, 316, 380)
    chkFold.value = True
    chkLabels.value = True
    chkMarkers.value = False
    optNew.value = True

    Set lblStatus = modModernUI.AddLabel(Me, "lblStatus", "", 12, 342, 420, 54, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "create", "Create map", 12, 402, 110, 24, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "remove", "Remove painted map", 130, 402, 140, 24)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "close", "Close", 356, 402, 76, 24)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
    EnableChoices
End Sub

Public Function ForBook() As String
    ForBook = mBook
End Function

Private Sub optNew_Change()
    EnableChoices
End Sub

Private Sub optPaint_Change()
    EnableChoices
End Sub

Private Sub EnableChoices()
    If chkMarkers Is Nothing Then Exit Sub          ' Change fires while the window is being built
    chkFold.Enabled = optNew.value
    chkLabels.Enabled = optNew.value
    chkMarkers.Enabled = optPaint.value
End Sub

' Called by the flat buttons (clsFlatButton).
Public Sub OnFlatButton(ByVal key As String)
    Dim i As Long, ws As Worksheet
    Select Case key
        Case "all"
            For i = 0 To lstSheets.ListCount - 1
                lstSheets.Selected(i) = True
            Next i
        Case "active"
            If ActiveWorkbook Is Nothing Then Exit Sub
            If ActiveWorkbook.name <> mBook Then Exit Sub
            For Each ws In ActiveWorkbook.Worksheets
                If i < lstSheets.ListCount Then lstSheets.Selected(i) = (ws Is ActiveSheet)
                i = i + 1
            Next ws
        Case "create": CreateMap
        Case "remove": RemoveMap
        Case "close": Unload Me
    End Select
End Sub

Private Sub CreateMap()
    Dim wb As Workbook, names() As String, n As Long, i As Long, skipped As String, painted As Long, x As Long
    On Error GoTo Failed
    Set wb = TheBook()
    If wb Is Nothing Then Exit Sub
    If wb.Worksheets.count <> lstSheets.ListCount Then
        lblStatus.caption = "Worksheets were added or removed. Close this window and open it again."
        Exit Sub
    End If
    ReDim names(1 To lstSheets.ListCount)
    For i = 0 To lstSheets.ListCount - 1
        If lstSheets.Selected(i) Then n = n + 1: names(n) = wb.Worksheets(i + 1).name
    Next i
    If n = 0 Then lblStatus.caption = "Tick at least one worksheet.": Exit Sub
    ReDim Preserve names(1 To n)
    If optPaint.value Then
        If Not modModelMapPaint.OkToPaint(wb) Then
            lblStatus.caption = "Nothing was changed. Open the model read-only or make a copy, or choose a new workbook."
            Exit Sub
        End If
    End If

    lblStatus.caption = "Reading " & mBook & " ..."
    Me.Repaint
    Application.cursor = xlWait
    CloseAnalysis
    modModelMap.BuildMap wb, names
    lblStatus.caption = "Drawing the map ..."
    Me.Repaint
    If optPaint.value Then
        painted = modModelMapPaint.PaintMap(wb, chkMarkers.value, skipped)
        modModelMapReport.ExportMap False, False, False
        lblStatus.caption = "Painted " & painted & " worksheet" & IIf(painted = 1, "", "s") & " of " & mBook & "." & _
            IIf(Len(skipped) > 0, "  Not painted: " & skipped & ".", "") & "  The statistics and lists are in a new workbook."
    Else
        modModelMapReport.ExportMap True, chkFold.value, chkLabels.value
    End If
    x = IIf(optPaint.value, 0, 1)
    modModelMap.ReleaseMap                          ' gives the memory back
    Application.cursor = xlDefault
    If x = 1 Then Unload Me                         ' the new workbook is in front now; paint keeps the window for Remove
    Exit Sub
Failed:
    Application.cursor = xlDefault
    lblStatus.caption = "The map stopped: " & Err.description
    modModelMap.ReleaseMap
End Sub

Private Sub RemoveMap()
    Dim wb As Workbook, n As Long, skipped As String
    On Error GoTo Failed
    Set wb = TheBook()
    If wb Is Nothing Then Exit Sub
    n = modModelMapPaint.RemovePaint(wb, skipped)
    lblStatus.caption = IIf(n = 0, "There is no painted map to remove.", "Removed from " & n & " worksheet" & IIf(n = 1, "", "s") & ".") & _
        IIf(Len(skipped) > 0, "  Still painted, because protected: " & skipped & ".", "")
    Exit Sub
Failed:
    lblStatus.caption = "The painted map could not be removed: " & Err.description
End Sub

Private Function TheBook() As Workbook
    On Error Resume Next
    Set TheBook = Workbooks(mBook)
    If TheBook Is Nothing Then lblStatus.caption = mBook & " is no longer open."
End Function

' Workbook Analysis and Model Map share the module that reads the workbook, and it holds one at a time.
Private Sub CloseAnalysis()
    Dim i As Long
    For i = VBA.UserForms.count - 1 To 0 Step -1
        If TypeOf VBA.UserForms(i) Is frmWorkbookAnalysis Then Unload VBA.UserForms(i)
    Next i
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub cmdEscape_Click()
    Unload Me
End Sub

Private Sub UserForm_Terminate()
    Set mButtons = Nothing
End Sub
