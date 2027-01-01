VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmXLEdgeSettings 
   Caption         =   "UserForm1"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   OleObjectBlob   =   "frmXLEdgeSettings.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmXLEdgeSettings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  Settings, on three flat tabs: Constants, Companies, Shortcuts.
'  Controls are created at run time with modModernUI's helpers. WithEvents is what lets
'  a control created in code still fire events; controls we never react to are plain.
' ----------------------------------------------------------------------------
Private lblConstName  As MSForms.label
Private lblHint       As MSForms.label
Private txtValue      As MSForms.TextBox
Private txtCompany    As MSForms.TextBox
Private cboValue      As MSForms.ComboBox       ' v2.4: Yes / No settings
Private chkShortcuts  As MSForms.CheckBox
Private lblKeyProblem As MSForms.label
Private cboKey(1 To 10) As MSForms.ComboBox     ' SHORTCUT_COUNT of them
Private lblUse(1 To 10) As MSForms.label

Private WithEvents lstConstants As MSForms.ListBox
Attribute lstConstants.VB_VarHelpID = -1
Private WithEvents lstCompanies As MSForms.ListBox
Attribute lstCompanies.VB_VarHelpID = -1
Private WithEvents fraConst   As MSForms.Frame
Attribute fraConst.VB_VarHelpID = -1
Private WithEvents fraComp    As MSForms.Frame
Attribute fraComp.VB_VarHelpID = -1
Private WithEvents fraKeys    As MSForms.Frame
Attribute fraKeys.VB_VarHelpID = -1
Private WithEvents cmdEscape  As MSForms.CommandButton
Attribute cmdEscape.VB_VarHelpID = -1
Private lblTabLine As MSForms.label
Private btnUpdate  As clsFlatButton
Private mTabs(0 To 2) As clsFlatButton
Private mButtons   As Collection
Private mWatches   As Collection
Private mLoading   As Boolean

' ----------------------------------------------------------------------------
'  Working copies.
'
'  The form edits THESE, never the worksheet. Nothing touches the reference
'  sheet until Save is clicked -- which is what makes Cancel actually cancel.
' ----------------------------------------------------------------------------
Private mKeys()   As String
Private mVals()   As Variant
Private mCount    As Long
Private mCompanies As Collection
Private mSaved    As Boolean

' Value kinds, used for validation and for formatting the display.
Private Enum eValType
    vtNumber = 1
    vtDate = 2
    vtText = 3
    vtYesNo = 4
End Enum

' ============================================================================
'  Setup
' ============================================================================

Private Sub UserForm_Initialize()
    BuildLayout
    LoadConstants
    LoadCompanies
    RefreshConstantList
    RefreshCompanyList
    ShowSelectedConstant
    LoadShortcuts
    ShowTab 0
End Sub

Private Sub BuildLayout()
    Dim i As Long, caps As Variant
    Me.caption = "XL Edge Settings"
    Me.width = 480 + (Me.width - Me.InsideWidth)
    Me.Height = 400 + (Me.Height - Me.InsideHeight)
    modModernUI.StyleForm Me
    Set mButtons = New Collection
    Set mWatches = New Collection

    caps = Array("Constants", "Companies", "Shortcuts")
    For i = 0 To 2
        Set mTabs(i) = modModernUI.AddFlatButton(Me, Me, "tab" & i, CStr(caps(i)), 12 + i * 100, 10, 96, 24)
        mButtons.Add mTabs(i)
    Next i
    Set lblTabLine = modModernUI.AddLabel(Me, "lblTabLine", "", 12, 34, 96, 3)
    lblTabLine.BackStyle = 1
    lblTabLine.BackColor = modModernUI.UI_ACCENT

    Set fraConst = modModernUI.AddPanel(Me, "fraConst", 12, 44, 456, 312)
    BuildConstantsPage
    Set fraComp = modModernUI.AddPanel(Me, "fraComp", 12, 44, 456, 312)
    BuildCompaniesPage
    Set fraKeys = modModernUI.AddPanel(Me, "fraKeys", 12, 44, 456, 312)
    BuildShortcutsPage

    ' Enter deliberately does nothing: after typing a value it would save and close the form, when
    ' what the user almost certainly meant was "apply this one edit". Save stays a click.
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "save", "Save", 294, 364, 84, 24, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "cancel", "Cancel", 384, 364, 84, 24)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
End Sub

Private Sub ShowTab(ByVal idx As Long)
    fraConst.Visible = (idx = 0)
    fraComp.Visible = (idx = 1)
    fraKeys.Visible = (idx = 2)
    lblTabLine.Left = mTabs(idx).LabelControl.Left
End Sub

Private Sub BuildConstantsPage()
    modModernUI.AddLabel fraConst, "lblListHdr", "Click a setting to edit its value:", 0, 4, 400, 14, True
    Set lstConstants = modModernUI.AddList(fraConst, "lstConstants", 0, 20, 454, 176)
    lstConstants.ColumnCount = 2
    lstConstants.ColumnWidths = "200 pt;246 pt"

    Set lblConstName = modModernUI.AddLabel(fraConst, "lblConstName", "", 0, 204, 454, 14, False, True)
    Set txtValue = modModernUI.AddText(fraConst, "txtValue", 0, 220, 356, 34)
    txtValue.Multiline = True                  ' the footer text is long
    txtValue.WordWrap = True
    txtValue.EnterKeyBehavior = False

    ' A Yes / No setting is edited with this drop-down instead of the text box; it
    ' sits in the same spot, and ShowSelectedConstant shows whichever one applies.
    Set cboValue = modModernUI.AddCombo(fraConst, "cboValue", 0, 220, 120, Array("Yes", "No"))
    cboValue.Visible = False

    Set btnUpdate = modModernUI.AddFlatButton(fraConst, Me, "update", "Update", 364, 220, 90, 24)
    mButtons.Add btnUpdate
    Set lblHint = modModernUI.AddLabel(fraConst, "lblHint", "", 0, 260, 454, 50, True)
End Sub

Private Sub BuildCompaniesPage()
    Dim i As Long, keys As Variant, caps As Variant, tops As Variant
    modModernUI.AddLabel fraComp, "lblCoHdr", "Names cycled by the Insert Company Name button:", 0, 4, 400, 14, True
    Set lstCompanies = modModernUI.AddList(fraComp, "lstCompanies", 0, 20, 320, 222)
    Set txtCompany = modModernUI.AddText(fraComp, "txtCompany", 0, 250, 320)
    modModernUI.AddLabel fraComp, "lblCoTip", "Type a name above, then Add. Select a row and use Rename or Remove. " & _
                         "Order here is the order the button cycles through.", 0, 276, 454, 30, True
    keys = Array("add", "rename", "remove", "up", "down")
    caps = Array("Add", "Rename...", "Remove", "Move Up", "Move Down")
    tops = Array(20, 48, 76, 114, 142)
    For i = 0 To 4
        mButtons.Add modModernUI.AddFlatButton(fraComp, Me, CStr(keys(i)), CStr(caps(i)), 330, tops(i), 124, 24)
    Next i
End Sub

Private Sub BuildShortcutsPage()
    Dim i As Long, n As Long, t As Single, items() As String, w As clsComboWatch
    Set chkShortcuts = modModernUI.AddCheck(fraKeys, "chkShortcuts", "Use the XL Edge shortcuts", 0, 2, 300)
    ReDim items(0 To Len(modShortcuts.SHORTCUT_CHOICES))
    items(0) = "Off"
    For n = 1 To Len(modShortcuts.SHORTCUT_CHOICES)
        items(n) = "Ctrl-Shift-" & Mid$(modShortcuts.SHORTCUT_CHOICES, n, 1)
    Next n
    t = 26
    For i = 1 To modShortcuts.SHORTCUT_COUNT
        modModernUI.AddLabel fraKeys, "lblKey" & i, modShortcuts.ShortcutName(i), 0, t + 3, 166, 14
        Set cboKey(i) = modModernUI.AddCombo(fraKeys, "cboKey" & i, 168, t, 92, items)
        Set lblUse(i) = modModernUI.AddLabel(fraKeys, "lblUse" & i, "", 268, t + 3, 186, 14, True)
        Set w = New clsComboWatch
        w.Watch cboKey(i), Me, CStr(i)
        mWatches.Add w
        t = t + 23.5
    Next i
    Set lblKeyProblem = modModernUI.AddLabel(fraKeys, "lblKeyProblem", "", 0, 264, 454, 14)
    lblKeyProblem.ForeColor = modModernUI.UI_ERROR
    modModernUI.AddLabel fraKeys, "lblKeyTip", "Off leaves the key to Excel. Changes apply when you click Save.", 0, 288, 320, 14, True
    mButtons.Add modModernUI.AddFlatButton(fraKeys, Me, "resetkeys", "Reset to defaults", 330, 284, 124, 24)
End Sub

' ============================================================================
'  Shortcuts page
' ============================================================================
Private Sub LoadShortcuts()
    chkShortcuts.value = AddInStorage.USE_XLEDGE_SHORTCUTS
    ShowKeys modShortcuts.ParseShortcutKeys(AddInStorage.SHORTCUT_KEYS)
End Sub

Private Sub ShowKeys(ByVal keys As Variant)
    Dim i As Long
    mLoading = True
    For i = 1 To modShortcuts.SHORTCUT_COUNT
        If Len(keys(i)) = 0 Then cboKey(i).ListIndex = 0 Else cboKey(i).ListIndex = InStr(modShortcuts.SHORTCUT_CHOICES, keys(i))
    Next i
    mLoading = False
    OnComboChange ""
End Sub

Private Function ShownKeys() As Variant
    Dim k() As String, i As Long
    ReDim k(1 To modShortcuts.SHORTCUT_COUNT)
    For i = 1 To modShortcuts.SHORTCUT_COUNT
        If cboKey(i).ListIndex > 0 Then k(i) = Mid$(modShortcuts.SHORTCUT_CHOICES, cboKey(i).ListIndex, 1)
    Next i
    ShownKeys = k
End Function

' Any of the key lists changed (called by clsComboWatch).
Public Sub OnComboChange(ByVal key As String)
    Dim i As Long, k As Variant, use As String
    If mLoading Then Exit Sub
    k = ShownKeys()
    For i = 1 To modShortcuts.SHORTCUT_COUNT
        use = modShortcuts.ExcelsOwnUse(k(i))
        lblUse(i).caption = IIf(Len(use) > 0, "In Excel: " & use, "")
    Next i
    lblKeyProblem.caption = modShortcuts.ShortcutClash(k)
End Sub

' ============================================================================
'  Per-setting metadata
'
'  Kept here rather than on the sheet so tblConstants stays two plain columns.
'  If you add a new setting, add it to both Select Case blocks -- an unlisted
'  key still works, it just gets treated as a number with no hint text.
' ============================================================================

Private Function KeyType(ByVal key As String) As eValType
    Select Case UCase$(Trim$(key))
        Case "PERIOD_END", "ITD_START"
            KeyType = vtDate
        Case "MYFOOTER"
            KeyType = vtText
        Case "CHECK_FOR_UPDATES"
            KeyType = vtYesNo
        Case Else
            KeyType = vtNumber
    End Select
End Function

Private Function KeyHint(ByVal key As String) As String
    Select Case UCase$(Trim$(key))
        Case "PERIOD_END"
            KeyHint = "Last day of the reporting period. Drives the timeline slicers " & _
                      "and the month / quarter / year start dates."
        Case "ITD_START"
            KeyHint = "Inception-to-date start. The earliest date any ITD timeline filter reaches back to."
        Case "FORMULABAR_HEIGHT_SM"
            KeyHint = "Collapsed formula bar height, in lines. Used by the Expand and " & _
                      "Collapse Formula Bar command."
        Case "FORMULABAR_HEIGHT_LG"
            KeyHint = "Expanded formula bar height, in lines. Used by the Expand and " & _
                      "Collapse Formula Bar command."
        Case "HEADER_ROW_HEIGHT_SINGLE"
            KeyHint = "Row height, in points, for a pivot header that occupies one row."
        Case "HEADER_ROW_HEIGHT_MULTI"
            KeyHint = "Row height, in points, for each row of a multi-row pivot header."
        Case "DEFAULT_ROW_HEIGHT"
            KeyHint = "Row height, in points, applied by the Set Row Heights buttons."
        Case "DEFAULT_COLUMN_WIDTH"
            KeyHint = "Column width, in characters, applied by the Set Column Widths buttons."
        Case "FOOTER_FONT_SIZE"
            KeyHint = "Point size of the page footer. Stored separately from the wording so " & _
                      "you never have to type Excel's '&' formatting codes."
        Case "MYFOOTER"
            KeyHint = "Confidentiality text printed in the page footer. Plain wording only -- " & _
                      "the point size is applied automatically from FOOTER_FONT_SIZE."
        Case "CHECK_FOR_UPDATES"
            If modEdition.UPDATES_ENABLED Then
                KeyHint = "Yes: once a day, a few seconds after Excel starts, XL Edge reads one small file " & _
                          "from its GitHub releases page and tells you if a newer version is out. Nothing " & _
                          "is installed without your OK. No: it never checks (Check for Updates on the " & _
                          "ribbon still works)."
            Else
                KeyHint = "Not used by this edition: its updates are distributed by your administrator, " & _
                          "so it never checks for them itself."
            End If
        Case Else
            KeyHint = "(No description available for this setting.)"
    End Select
End Function

' What the list and the heading show for a setting. Most show their key; a setting
' with a question-style label shows that instead. The key itself never changes.
Private Function KeyLabel(ByVal key As String) As String
    Select Case UCase$(Trim$(key))
        Case "CHECK_FOR_UPDATES"
            KeyLabel = "Check for XL Edge updates?"
        Case Else
            KeyLabel = key
    End Select
End Function

Private Function TypeLabel(ByVal t As eValType) As String
    Select Case t
        Case vtDate:   TypeLabel = "date"
        Case vtText:   TypeLabel = "text"
        Case vtYesNo:  TypeLabel = "Yes / No"
        Case Else:     TypeLabel = "number"
    End Select
End Function

' These two are set on the Shortcuts page, so the Constants list leaves them out.
Private Function IsShortcutKey(ByVal key As String) As Boolean
    IsShortcutKey = (StrComp(key, "USE_XLEDGE_SHORTCUTS", vbTextCompare) = 0 Or StrComp(key, "SHORTCUT_KEYS", vbTextCompare) = 0)
End Function

' Format a stored value for display.
Private Function DisplayValue(ByVal key As String, ByVal v As Variant) As String
    If IsEmpty(v) Then Exit Function
    Select Case KeyType(key)
        Case vtDate
            If IsDate(v) Then
                DisplayValue = Format$(CDate(v), "m/d/yyyy")
            Else
                DisplayValue = CStr(v)
            End If
        Case vtYesNo
            DisplayValue = IIf(AddInStorage.ParseYesNo(v, True), "Yes", "No")
        Case Else
            DisplayValue = CStr(v)
    End Select
End Function

' ============================================================================
'  Load / refresh
' ============================================================================

Private Sub LoadConstants()
    Dim keys As Variant
    keys = AddInStorage.ConstantKeys()

    mCount = 0
    ReDim mKeys(0 To 0)
    ReDim mVals(0 To 0)
    If Not AddInStorage.HasItems(keys) Then Exit Sub

    mCount = UBound(keys) - LBound(keys) + 1
    ReDim mKeys(1 To mCount)
    ReDim mVals(1 To mCount)

    Dim i As Long, src As Long
    src = LBound(keys)
    For i = 1 To mCount
        mKeys(i) = Trim$(CStr(keys(src)))
        mVals(i) = AddInStorage.ConstantValue(mKeys(i))
        src = src + 1
    Next i
End Sub

Private Sub LoadCompanies()
    Set mCompanies = New Collection

    Dim names As Variant
    names = AddInStorage.CompanyList()
    If Not AddInStorage.HasItems(names) Then Exit Sub

    Dim i As Long
    For i = LBound(names) To UBound(names)
        mCompanies.Add CStr(names(i))
    Next i
End Sub

Private Sub RefreshConstantList()
    Dim keep As Long
    keep = lstConstants.ListIndex

    lstConstants.Clear
    Dim i As Long
    For i = 1 To mCount
        If Not IsShortcutKey(mKeys(i)) Then
            lstConstants.AddItem KeyLabel(mKeys(i))
            lstConstants.List(lstConstants.ListCount - 1, 1) = DisplayValue(mKeys(i), mVals(i))
            lstConstants.List(lstConstants.ListCount - 1, 2) = i          ' not shown: which setting this row is
        End If
    Next i

    If keep >= 0 And keep < lstConstants.ListCount Then
        lstConstants.ListIndex = keep
    ElseIf lstConstants.ListCount > 0 Then
        lstConstants.ListIndex = 0
    End If
End Sub

Private Sub RefreshCompanyList()
    Dim keep As Long
    keep = lstCompanies.ListIndex

    lstCompanies.Clear
    Dim i As Long
    For i = 1 To mCompanies.count
        lstCompanies.AddItem mCompanies(i)
    Next i

    If keep >= 0 And keep < lstCompanies.ListCount Then
        lstCompanies.ListIndex = keep
    ElseIf lstCompanies.ListCount > 0 Then
        lstCompanies.ListIndex = 0
    End If
End Sub

' Which setting is selected: its place in mKeys, 0 for none.
Private Function SelectedConstant() As Long
    If lstConstants.ListIndex >= 0 Then SelectedConstant = CLng(lstConstants.List(lstConstants.ListIndex, 2))
End Function

Private Sub ShowSelectedConstant()
    Dim i As Long
    i = SelectedConstant()
    If i < 1 Or i > mCount Then
        lblConstName.caption = ""
        lblHint.caption = ""
        txtValue.text = ""
        txtValue.Enabled = False
        txtValue.Visible = True
        cboValue.Visible = False
        btnUpdate.Enabled = False
        Exit Sub
    End If

    Dim yn As Boolean
    yn = (KeyType(mKeys(i)) = vtYesNo)
    txtValue.Visible = Not yn
    cboValue.Visible = yn
    txtValue.Enabled = True
    btnUpdate.Enabled = True
    lblConstName.caption = KeyLabel(mKeys(i)) & "   (" & TypeLabel(KeyType(mKeys(i))) & ")"
    lblHint.caption = KeyHint(mKeys(i))
    If yn Then
        cboValue.value = DisplayValue(mKeys(i), mVals(i))
        txtValue.text = ""
    Else
        txtValue.text = DisplayValue(mKeys(i), mVals(i))
    End If
End Sub

' ============================================================================
'  Constants page events
' ============================================================================

Private Sub lstConstants_Click()
    ShowSelectedConstant
End Sub

Private Sub UpdateConstant()
    Dim i As Long
    i = SelectedConstant()
    If i < 1 Or i > mCount Then Exit Sub

    Dim raw As String
    If KeyType(mKeys(i)) = vtYesNo Then
        raw = Trim$(CStr(cboValue.value))
    Else
        raw = Trim$(txtValue.text)
    End If

    ' Validate against the setting's kind BEFORE accepting it. Catching a bad
    ' entry here is the whole reason the form exists -- the same typo made
    ' directly on the sheet would silently fall back to the built-in default.
    Select Case KeyType(mKeys(i))

        Case vtDate
            If Not IsDate(raw) Then
                MsgBox mKeys(i) & " must be a date, for example 6/30/2026." & vbCrLf & vbCrLf & _
                       "'" & raw & "' was not recognised.", vbExclamation, "XL Edge Settings"
                txtValue.SetFocus
                Exit Sub
            End If
            mVals(i) = CDate(raw)

        Case vtYesNo
            If raw <> "Yes" And raw <> "No" Then
                MsgBox "Choose Yes or No.", vbExclamation, "XL Edge Settings"
                cboValue.SetFocus
                Exit Sub
            End If
            mVals(i) = raw

        Case vtNumber
            If Len(raw) = 0 Or Not IsNumeric(raw) Then
                MsgBox mKeys(i) & " must be a number." & vbCrLf & vbCrLf & _
                       "'" & raw & "' was not recognised.", vbExclamation, "XL Edge Settings"
                txtValue.SetFocus
                Exit Sub
            End If
            If CDbl(raw) < 0 Then
                MsgBox mKeys(i) & " cannot be negative.", vbExclamation, "XL Edge Settings"
                txtValue.SetFocus
                Exit Sub
            End If
            mVals(i) = CDbl(raw)

        Case Else
            If InStr(1, raw, "&") > 0 Then
                If MsgBox("'&' has a special meaning in an Excel footer -- it starts a " & _
                          "formatting code, so the text after it may not print as typed." & vbCrLf & vbCrLf & _
                          "Keep it anyway?", vbQuestion + vbYesNo, "XL Edge Settings") = vbNo Then
                    txtValue.SetFocus
                    Exit Sub
                End If
            End If
            mVals(i) = raw

    End Select

    RefreshConstantList
    ShowSelectedConstant
End Sub

' ============================================================================
'  Companies page events
' ============================================================================

Private Sub AddCompany()
    Dim s As String
    s = Trim$(txtCompany.text)
    If Len(s) = 0 Then
        MsgBox "Type a name in the box first.", vbInformation, "XL Edge Settings"
        txtCompany.SetFocus
        Exit Sub
    End If
    If CompanyExists(s) Then
        MsgBox "'" & s & "' is already in the list.", vbInformation, "XL Edge Settings"
        txtCompany.SetFocus
        Exit Sub
    End If

    mCompanies.Add s
    txtCompany.text = ""
    RefreshCompanyList
    lstCompanies.ListIndex = lstCompanies.ListCount - 1
    txtCompany.SetFocus
End Sub

Private Sub RenameCompany()
    Dim i As Long
    i = lstCompanies.ListIndex + 1
    If i < 1 Then
        MsgBox "Select a name to rename.", vbInformation, "XL Edge Settings"
        Exit Sub
    End If

    Dim s As String
    If Not modPrompts.AskText("Rename Company", "New name:", mCompanies(i), s) Then Exit Sub
    s = Trim$(s)
    If Len(s) = 0 Then Exit Sub
    If StrComp(s, mCompanies(i), vbTextCompare) <> 0 Then
        If CompanyExists(s) Then
            MsgBox "'" & s & "' is already in the list.", vbInformation, "XL Edge Settings"
            Exit Sub
        End If
    End If

    ' A Collection has no "replace" -- remove then insert at the same position
    ' so the cycling order is preserved.
    ReplaceCompany i, s
    RefreshCompanyList
    lstCompanies.ListIndex = i - 1
End Sub

Private Sub RemoveCompany()
    Dim i As Long
    i = lstCompanies.ListIndex + 1
    If i < 1 Then
        MsgBox "Select a name to remove.", vbInformation, "XL Edge Settings"
        Exit Sub
    End If

    If MsgBox("Remove '" & mCompanies(i) & "' from the list?", _
              vbQuestion + vbYesNo, "XL Edge Settings") = vbNo Then Exit Sub

    mCompanies.Remove i
    RefreshCompanyList
    If lstCompanies.ListCount > 0 Then
        If i - 1 < lstCompanies.ListCount Then
            lstCompanies.ListIndex = i - 1
        Else
            lstCompanies.ListIndex = lstCompanies.ListCount - 1
        End If
    End If
End Sub

Private Sub MoveCompany(ByVal delta As Long)
    Dim i As Long, j As Long
    i = lstCompanies.ListIndex + 1
    If i < 1 Then Exit Sub
    j = i + delta
    If j < 1 Or j > mCompanies.count Then Exit Sub

    Dim s As String
    s = mCompanies(i)
    mCompanies.Remove i
    If j > mCompanies.count Then
        mCompanies.Add s
    Else
        mCompanies.Add s, , j
    End If

    RefreshCompanyList
    lstCompanies.ListIndex = j - 1
End Sub

Private Sub ReplaceCompany(ByVal pos As Long, ByVal newName As String)
    mCompanies.Remove pos
    If pos > mCompanies.count Then
        mCompanies.Add newName
    Else
        mCompanies.Add newName, , pos
    End If
End Sub

Private Function CompanyExists(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To mCompanies.count
        If StrComp(mCompanies(i), s, vbTextCompare) = 0 Then
            CompanyExists = True
            Exit Function
        End If
    Next i
End Function

' ============================================================================
'  Save / Cancel
' ============================================================================

Private Sub SaveAll()
    On Error GoTo Failed

    If Not AddInStorage.StorageReady() Then
        MsgBox "The add-in's reference sheet could not be found, so settings " & _
               "cannot be saved." & vbCrLf & vbCrLf & _
               "The add-in will keep running on its built-in defaults.", _
               vbExclamation, "XL Edge Settings"
        Exit Sub
    End If

    If Len(modShortcuts.ShortcutClash(ShownKeys())) > 0 Then
        ShowTab 2                           ' the page says which key is used twice
        Exit Sub
    End If

    ' A settings table from before 2.47 has no row for the keys.
    If Not AddInStorage.HasConstant("SHORTCUT_KEYS") Then
        AddInStorage.EnsureConstant "SHORTCUT_KEYS", modShortcuts.ShortcutKeysText(ShownKeys())
    End If

    Dim failedKeys As String
    Dim i As Long
    For i = 1 To mCount
        If StrComp(mKeys(i), "USE_XLEDGE_SHORTCUTS", vbTextCompare) = 0 Then mVals(i) = IIf(chkShortcuts.value, "Yes", "No")
        If StrComp(mKeys(i), "SHORTCUT_KEYS", vbTextCompare) = 0 Then mVals(i) = modShortcuts.ShortcutKeysText(ShownKeys())
        If Not AddInStorage.SetConstant(mKeys(i), mVals(i)) Then
            failedKeys = failedKeys & vbCrLf & "   " & mKeys(i) & _
                         "  -  " & AddInStorage.LastError
        End If
    Next i

    ' Collection -> 1-based array for the storage layer.
    Dim names As Variant
    If mCompanies.count > 0 Then
        ReDim names(1 To mCompanies.count)
        For i = 1 To mCompanies.count
            names(i) = mCompanies(i)
        Next i
    Else
        names = Array()
    End If

    If Not AddInStorage.SetCompanyList(names) Then
        MsgBox "The company list could not be written to the reference sheet." & vbCrLf & vbCrLf & _
               AddInStorage.LastError, vbExclamation, "XL Edge Settings"
        Exit Sub
    End If

    ' Persist the .XLAM itself. Without this the edits live only in memory and
    ' Excel discards them at shutdown without ever prompting.
    AddInStorage.SaveStorage
    AddInStorage.InvalidateCache

    If Len(failedKeys) > 0 Then
        MsgBox "Settings saved, but these keys were not found in tblConstants " & _
               "and were skipped:" & vbCrLf & failedKeys, vbExclamation, "XL Edge Settings"
    End If

    mSaved = True
    Me.Hide                     ' Hide, not Unload -- see the Saved property below
    Exit Sub

Failed:
    MsgBox "Could not save settings." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, vbExclamation, "XL Edge Settings"
End Sub

Public Sub OnFlatButton(ByVal key As String)
    Select Case key
        Case "tab0", "tab1", "tab2": ShowTab CLng(Right$(key, 1))
        Case "update": UpdateConstant
        Case "add": AddCompany
        Case "rename": RenameCompany
        Case "remove": RemoveCompany
        Case "up": MoveCompany -1
        Case "down": MoveCompany 1
        Case "resetkeys": ShowKeys modShortcuts.DefaultShortcutKeys()
        Case "save": SaveAll
        Case "cancel": Me.Hide
    End Select
End Sub

Private Sub cmdEscape_Click()
    Me.Hide
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub fraConst_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub fraComp_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub fraKeys_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

' True if the user saved rather than cancelled.
'
' This is why the buttons call Me.Hide instead of Unload Me: unloading destroys
' the form's variables, so the calling macro would have nothing left to read.
' Hiding returns control to the caller with the object still intact; the caller
' unloads it when done.
Public Property Get Saved() As Boolean
    Saved = mSaved
End Property
