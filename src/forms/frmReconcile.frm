VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmReconcile
   Caption         =   "Reconcile Two Lists"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmReconcile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  Reconcile Two Lists: which lists, which columns, which rules. The buttons only
'  set Action and hide the window; modReconcile.UI_ReconcileLists does the work and
'  shows the window again when needed (a range cannot be picked while it is open).
' ----------------------------------------------------------------------------
Private Const W As Single = 440
Private lblRange(1 To 2) As MSForms.label
Private cboKey(1 To 2) As MSForms.ComboBox
Private cboKey2(1 To 2) As MSForms.ComboBox
Private cboAmt(1 To 2) As MSForms.ComboBox
Private txtTol As MSForms.TextBox
Private chkFlip As MSForms.CheckBox
Private chkLoose As MSForms.CheckBox
Private chkZeros As MSForms.CheckBox
Private lblStatus As MSForms.label
Private WithEvents fraA As MSForms.Frame
Attribute fraA.VB_VarHelpID = -1
Private WithEvents fraB As MSForms.Frame
Attribute fraB.VB_VarHelpID = -1
Private WithEvents cmdEscape As MSForms.CommandButton
Attribute cmdEscape.VB_VarHelpID = -1
Private mButtons As Collection
Private mList(1 To 2) As Range
Private mAction As String

Private Sub UserForm_Initialize()
    Me.width = W + 24 + (Me.width - Me.InsideWidth)
    Me.Height = 424 + (Me.Height - Me.InsideHeight)
    modModernUI.StyleForm Me
    Set mButtons = New Collection
    modModernUI.AddLabel Me, "lblWhat", "Adds up the amounts per key in each list and compares them. The result goes into a new " & _
                         "workbook; your lists are not changed.", 12, 10, W, 28, True
    Set fraA = modModernUI.AddPanel(Me, "fraA", 12, 42, W, 112, True)
    BuildList 1, fraA
    Set fraB = modModernUI.AddPanel(Me, "fraB", 12, 162, W, 112, True)
    BuildList 2, fraB

    modModernUI.AddLabel Me, "lblTol", "Differences up to this amount count as matched:", 12, 287, 230, 14
    Set txtTol = modModernUI.AddText(Me, "txtTol", 244, 284, 70)
    txtTol.text = Format$(0, "0.00")
    Set chkFlip = modModernUI.AddCheck(Me, "chkFlip", "Reverse the sign of list B (for example, when one side books credits as negative)", 12, 308, W)
    Set chkLoose = modModernUI.AddCheck(Me, "chkLoose", "Ignore capitals and extra spaces in keys", 12, 326, W)
    chkLoose.value = True
    Set chkZeros = modModernUI.AddCheck(Me, "chkZeros", "Ignore leading zeros in keys, so that 00123 matches 123", 12, 344, W)
    Set lblStatus = modModernUI.AddLabel(Me, "lblStatus", "", 12, 366, W, 26)
    lblStatus.ForeColor = modModernUI.UI_ERROR
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "compare", "Compare", W + 12 - 174, 392, 92, 24, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "cancel", "Cancel", W + 12 - 76, 392, 76, 24)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
End Sub

Private Sub BuildList(ByVal side As Long, ByVal fra As MSForms.Frame)
    Dim L As String
    L = Chr$(64 + side)
    modModernUI.AddLabel fra, "lblList" & L, "List " & L, 8, 8, 40, 14, False, True
    Set lblRange(side) = modModernUI.AddLabel(fra, "lblRange" & L, "Not chosen yet", 50, 8, 286, 24, True)
    mButtons.Add modModernUI.AddFlatButton(fra, Me, "pick" & side, "Choose...", 344, 6, 86, 22)
    modModernUI.AddLabel fra, "lblKey" & L, "Key", 8, 42, 130, 14
    Set cboKey(side) = modModernUI.AddCombo(fra, "cboKey" & L, 8, 56, 134, Array())
    modModernUI.AddLabel fra, "lblKey2" & L, "Second key (optional)", 152, 42, 130, 14
    Set cboKey2(side) = modModernUI.AddCombo(fra, "cboKey2" & L, 152, 56, 134, Array())
    modModernUI.AddLabel fra, "lblAmt" & L, "Amount", 296, 42, 130, 14
    Set cboAmt(side) = modModernUI.AddCombo(fra, "cboAmt" & L, 296, 56, 134, Array())
    modModernUI.AddLabel fra, "lblTip" & L, "The first row of the range is read as headers.", 8, 86, 420, 14, True
End Sub

' Fills the lists of columns and makes a first guess the user can change.
Public Sub SetList(ByVal side As Long, ByVal rg As Range)
    Dim c As Long, s As String, v As Variant
    Set mList(side) = rg
    lblRange(side).caption = "[" & rg.Worksheet.Parent.name & "]" & rg.Worksheet.name & "!" & rg.Address(False, False) & _
                             "   (" & Format$(rg.rows.count - 1, "#,##0") & IIf(rg.rows.count = 2, " row)", " rows)")
    cboKey(side).Clear: cboKey2(side).Clear: cboAmt(side).Clear
    cboKey2(side).AddItem "(none)"
    For c = 1 To rg.Columns.count
        If c > 500 Then Exit For
        v = rg.cells(1, c).Value2
        s = ""
        If Not IsError(v) Then s = Trim$(CStr(v))
        If Len(s) = 0 Then s = "(column " & c & ")"
        cboKey(side).AddItem s: cboKey2(side).AddItem s: cboAmt(side).AddItem s
    Next c
    cboKey(side).ListIndex = 0
    cboKey2(side).ListIndex = 0
    For c = rg.Columns.count To 2 Step -1              ' the last column with a number in its first row
        If c <= cboAmt(side).ListCount Then
            If VarType(rg.cells(2, c).value) = vbDouble Or VarType(rg.cells(2, c).value) = vbCurrency Then Exit For
        End If
    Next c
    cboAmt(side).ListIndex = IIf(c > 1, c, cboAmt(side).ListCount) - 1
    ' The same headers as in the other list are the best guess of all.
    SameHeader cboKey(3 - side), cboKey(side)
    SameHeader cboKey2(3 - side), cboKey2(side)
    SameHeader cboAmt(3 - side), cboAmt(side)
    Say ""
End Sub

Private Sub SameHeader(ByVal from As MSForms.ComboBox, ByVal into As MSForms.ComboBox)
    Dim i As Long
    If from.ListIndex < 0 Then Exit Sub
    For i = 0 To into.ListCount - 1
        If StrComp(into.List(i), from.List(from.ListIndex), vbTextCompare) = 0 Then into.ListIndex = i: Exit Sub
    Next i
End Sub

Public Sub Say(ByVal s As String)
    lblStatus.caption = s
End Sub

Public Sub OnFlatButton(ByVal key As String)
    Dim x As Double
    If key = "compare" Then
        If mList(1) Is Nothing Or mList(2) Is Nothing Then Say "Choose both lists first.": Exit Sub
        If Not modModernUI.ReadNumber(txtTol.text, x) Or x < 0 Then
            Say "The tolerance must be a number, 0 or more."
            txtTol.SetFocus
            Exit Sub
        End If
    End If
    mAction = key
    Me.Hide
End Sub

Public Property Get Action() As String
    Action = mAction
End Property

Public Property Get ListRange(ByVal side As Long) As Range
    Set ListRange = mList(side)
End Property

Public Property Get KeyColumn(ByVal side As Long) As Long
    KeyColumn = cboKey(side).ListIndex + 1
End Property

Public Property Get SecondKey(ByVal side As Long) As Long
    SecondKey = cboKey2(side).ListIndex                ' 0 is "(none)"
End Property

Public Property Get AmountColumn(ByVal side As Long) As Long
    AmountColumn = cboAmt(side).ListIndex + 1
End Property

Public Property Get Tolerance() As Double
    Dim x As Double
    If modModernUI.ReadNumber(txtTol.text, x) Then Tolerance = x
End Property

Public Property Get FlipB() As Boolean
    FlipB = chkFlip.value
End Property

Public Property Get Loose() As Boolean
    Loose = chkLoose.value
End Property

Public Property Get DropZeros() As Boolean
    DropZeros = chkZeros.value
End Property

Private Sub cmdEscape_Click()
    OnFlatButton "cancel"
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        OnFlatButton "cancel"
    End If
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub fraA_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub fraB_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub
