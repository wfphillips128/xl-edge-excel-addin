VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCopyStyles
   Caption         =   "Copy Styles Between Workbooks"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmCopyStyles"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  Copy Styles Between Workbooks: from, to, which styles, and what to do when a
'  name is taken. The copying is in modCopyStyles.
'  Ticks are kept in mTicked, so they survive a change of the filter.
' ----------------------------------------------------------------------------
Private Const W As Single = 420
Private WithEvents cboFrom As MSForms.ComboBox
Attribute cboFrom.VB_VarHelpID = -1
Private WithEvents cboTo As MSForms.ComboBox
Attribute cboTo.VB_VarHelpID = -1
Private WithEvents txtFilter As MSForms.TextBox
Attribute txtFilter.VB_VarHelpID = -1
Private WithEvents chkBuiltIn As MSForms.CheckBox
Attribute chkBuiltIn.VB_VarHelpID = -1
Private WithEvents lstStyles As MSForms.ListBox
Attribute lstStyles.VB_VarHelpID = -1
Private WithEvents cmdEscape As MSForms.CommandButton
Attribute cmdEscape.VB_VarHelpID = -1
Private optKeep As MSForms.OptionButton
Private optReplace As MSForms.OptionButton
Private optAdd As MSForms.OptionButton
Private lblCount As MSForms.label
Private txtResult As MSForms.TextBox
Private mButtons As Collection
Private mTicked As Object
Private mBusy As Boolean

Private Sub UserForm_Initialize()
    Dim nm As Variant
    Me.caption = modCopyStyles.STYLES_TITLE
    Me.width = W + 24 + (Me.width - Me.InsideWidth)
    Me.Height = 470 + (Me.Height - Me.InsideHeight)
    modModernUI.StyleForm Me
    Set mButtons = New Collection
    Set mTicked = CreateObject("Scripting.Dictionary")
    mBusy = True

    modModernUI.AddLabel Me, "lblFrom", "From", 12, 13, 40, 14, False, True
    Set cboFrom = modModernUI.AddCombo(Me, "cboFrom", 52, 10, W - 40, Array())
    modModernUI.AddLabel Me, "lblTo", "To", 12, 39, 40, 14, False, True
    Set cboTo = modModernUI.AddCombo(Me, "cboTo", 52, 36, W - 40, Array())
    For Each nm In modCopyStyles.WorkbooksWithWindow()
        cboFrom.AddItem nm
        cboTo.AddItem nm
        If nm = ActiveWorkbook.name Then cboTo.ListIndex = cboTo.ListCount - 1
    Next nm
    If cboTo.ListIndex < 0 Then cboTo.ListIndex = 0
    cboFrom.ListIndex = IIf(cboTo.ListIndex = 0 And cboFrom.ListCount > 1, 1, 0)

    modModernUI.AddLabel Me, "lblFilter", "Styles whose name contains", 12, 69, 136, 14
    Set txtFilter = modModernUI.AddText(Me, "txtFilter", 150, 66, 150)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "all", "All", W + 12 - 104, 66, 48, 20)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "none", "None", W + 12 - 50, 66, 50, 20)
    Set lstStyles = modModernUI.AddList(Me, "lstStyles", 12, 92, W, 150)
    lstStyles.MultiSelect = 1                          ' fmMultiSelectMulti
    lstStyles.ListStyle = 1                            ' fmListStyleOption: tick boxes
    lstStyles.ColumnCount = 2
    lstStyles.ColumnWidths = "250 pt;150 pt"
    lstStyles.IntegralHeight = False
    lstStyles.Height = 150
    Set chkBuiltIn = modModernUI.AddCheck(Me, "chkBuiltIn", "Also list Excel's own styles (changing Normal changes the whole workbook)", 12, 246, W)
    Set lblCount = modModernUI.AddLabel(Me, "lblCount", "", 12, 266, W, 14, True)

    modModernUI.AddLabel Me, "lblClash", "When the destination already has a style with that name", 12, 288, W, 14, False, True
    Set optKeep = modModernUI.AddOption(Me, "optKeep", "Keep the existing one", 12, 303, 130, "clash")
    Set optReplace = modModernUI.AddOption(Me, "optReplace", "Replace it", 148, 303, 90, "clash")
    Set optAdd = modModernUI.AddOption(Me, "optAdd", "Add under a new name", 240, 303, 150, "clash")
    optKeep.value = True
    modModernUI.AddLabel Me, "lblNote", "Theme colors and fonts follow the destination's theme, so they can look different there. " & _
                         "This cannot be undone with Ctrl+Z.", 12, 326, W, 26, True
    Set txtResult = modModernUI.AddText(Me, "txtResult", 12, 358, W, 66)
    txtResult.Multiline = True
    txtResult.WordWrap = True
    txtResult.ScrollBars = fmScrollBarsVertical
    txtResult.Locked = True
    txtResult.TabStop = False
    txtResult.BackColor = modModernUI.UI_PANEL
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "copy", "Copy styles", W + 12 - 182, 436, 100, 24, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "close", "Close", W + 12 - 76, 436, 76, 24)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
    mBusy = False
    FillStyles
End Sub

Private Sub FillStyles()
    Dim st As Style, there As Object, n As Long, want As String
    If mBusy Then Exit Sub
    mBusy = True
    lstStyles.Clear
    want = LCase$(Trim$(txtFilter.text))
    Set there = modCopyStyles.StyleNames(Workbooks(cboTo.value))
    For Each st In Workbooks(cboFrom.value).Styles
        If chkBuiltIn.value Or Not st.BuiltIn Then
            If Len(want) = 0 Or InStr(LCase$(st.name), want) > 0 Then
                lstStyles.AddItem st.name
                lstStyles.List(n, 1) = IIf(there.Exists(LCase$(st.name)), "name is in the destination", "")
                If mTicked.Exists(st.name) Then lstStyles.Selected(n) = True
                n = n + 1
            End If
        End If
    Next st
    mBusy = False
    ShowCount
End Sub

Private Sub ShowCount()
    lblCount.caption = IIf(lstStyles.ListCount = 0, "No styles to list. ", "") & mTicked.count & " ticked"
End Sub

Private Sub cboFrom_Change()
    If mBusy Then Exit Sub
    mTicked.RemoveAll
    FillStyles
End Sub

Private Sub cboTo_Change()
    FillStyles
End Sub

Private Sub txtFilter_Change()
    FillStyles
End Sub

Private Sub chkBuiltIn_Click()
    Dim nm As Variant
    If mBusy Then Exit Sub
    If Not chkBuiltIn.value Then                       ' never copy something that is not on the list any more
        For Each nm In mTicked.keys
            If Workbooks(cboFrom.value).Styles(nm).BuiltIn Then mTicked.Remove nm
        Next nm
    End If
    FillStyles
End Sub

Private Sub lstStyles_Change()
    Dim i As Long
    If mBusy Then Exit Sub
    For i = 0 To lstStyles.ListCount - 1
        If lstStyles.Selected(i) Then
            mTicked(lstStyles.List(i, 0)) = True
        ElseIf mTicked.Exists(lstStyles.List(i, 0)) Then
            mTicked.Remove lstStyles.List(i, 0)
        End If
    Next i
    ShowCount
End Sub

Private Sub TickAll(ByVal tick As Boolean)
    Dim i As Long
    mBusy = True
    For i = 0 To lstStyles.ListCount - 1
        lstStyles.Selected(i) = tick
    Next i
    mBusy = False
    lstStyles_Change
End Sub

Public Sub OnFlatButton(ByVal key As String)
    Select Case key
        Case "all": TickAll True
        Case "none": TickAll False
        Case "copy": CopyTicked
        Case "close": Me.Hide
    End Select
End Sub

Private Sub CopyTicked()
    Dim mode As Long, nm As Variant, there As Object, n As Long, result As String, details As String
    On Error GoTo Failed
    If cboFrom.value = cboTo.value Then txtResult.text = "From and To are the same workbook.": Exit Sub
    If mTicked.count = 0 Then txtResult.text = "Tick at least one style.": Exit Sub
    mode = IIf(optReplace.value, modCopyStyles.SM_REPLACE, IIf(optAdd.value, modCopyStyles.SM_ADD, modCopyStyles.SM_KEEP))
    If mode = modCopyStyles.SM_REPLACE Then
        Set there = modCopyStyles.StyleNames(Workbooks(cboTo.value))
        For Each nm In mTicked.keys
            If there.Exists(LCase$(nm)) Then n = n + 1
        Next nm
        If n > 0 Then
            If Not modXLEdgeHelpers.ConfirmDestructive(n & " of the ticked styles are already in " & cboTo.value & "." & vbCrLf & vbCrLf & _
                "Replacing them changes every cell there that uses them, and it cannot be undone. Go on?", modCopyStyles.STYLES_TITLE) Then Exit Sub
        End If
    End If
    txtResult.text = "Copying ..."
    Me.Repaint
    Application.cursor = xlWait
    result = modCopyStyles.CopyStylesTo(Workbooks(cboFrom.value), Workbooks(cboTo.value), mTicked.keys, mode, details)
    Application.cursor = xlDefault
    FillStyles
    txtResult.text = result & IIf(Len(details) > 0, vbCrLf & details, "")
    txtResult.SelStart = 0
    Exit Sub
Failed:
    Application.cursor = xlDefault
    Application.ScreenUpdating = True
    txtResult.text = "The styles could not be copied: " & Err.description
End Sub

Private Sub cmdEscape_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub
