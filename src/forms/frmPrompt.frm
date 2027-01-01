VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPrompt
   Caption         =   "XL Edge"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmPrompt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  One question with OK and Cancel: a text box, or a list with optional choices under it.
'  Called only by modPrompts. Controls are created at run time (no designer file).
'  Enter = OK, Esc = Cancel, double-click a row of the list = OK.
' ----------------------------------------------------------------------------
Private Const M As Single = 14                       ' margin
Private Const W As Single = 300                      ' width inside the margins

Private txtAnswer As MSForms.TextBox
Private lblProblem As MSForms.label
Private WithEvents lstItems As MSForms.ListBox
Attribute lstItems.VB_VarHelpID = -1
Private WithEvents cmdEnter As MSForms.CommandButton
Attribute cmdEnter.VB_VarHelpID = -1
Private WithEvents cmdEscape As MSForms.CommandButton
Attribute cmdEscape.VB_VarHelpID = -1
Private mChoices As Collection
Private mButtons As Collection
Private mIsNumber As Boolean
Private mWhole As Boolean
Private mNotZero As Boolean
Private mNumber As Double
Private mOK As Boolean

Private Sub UserForm_Initialize()
    modModernUI.StyleForm Me
    Set mButtons = New Collection
    Set mChoices = New Collection
    Me.width = W + 2 * M + (Me.width - Me.InsideWidth)
End Sub

Private Function AddQuestion(ByVal title As String, ByVal prompt As String) As Single
    Dim c As MSForms.label
    Me.caption = title
    Set c = modModernUI.AddLabel(Me, "lblPrompt", prompt, M, 12, W, 14)
    c.AutoSize = True                                ' as tall as the text needs, at this width
    c.width = W
    AddQuestion = c.top + c.Height + 6
End Function

Public Sub SetUpText(ByVal title As String, ByVal prompt As String, ByVal startWith As String, _
                     ByVal note As String, ByVal isNumber As Boolean, _
                     Optional ByVal wholeOnly As Boolean, Optional ByVal notZero As Boolean)
    Dim t As Single, c As MSForms.label
    mIsNumber = isNumber
    mWhole = wholeOnly
    mNotZero = notZero
    t = AddQuestion(title, prompt)
    Set txtAnswer = modModernUI.AddText(Me, "txtAnswer", M, t, W)
    txtAnswer.text = startWith
    txtAnswer.SelStart = 0
    txtAnswer.SelLength = Len(startWith)
    t = t + 24
    If Len(note) > 0 Then
        Set c = modModernUI.AddLabel(Me, "lblNote", note, M, t, W, 12, True)
        c.AutoSize = True
        c.width = W
        t = c.top + c.Height + 2
    End If
    AddFooter t
    txtAnswer.TabIndex = 0
End Sub

Public Sub SetUpList(ByVal title As String, ByVal prompt As String, ByVal items As Variant, ByVal startAt As Long, _
                     ByVal choices As Variant, ByVal startChoice As Long)
    Dim t As Single, i As Long, n As Long, o As MSForms.OptionButton
    t = AddQuestion(title, prompt)
    n = UBound(items) - LBound(items) + 1
    Set lstItems = modModernUI.AddList(Me, "lstItems", M, t, W, n * 13.5 + 8)
    For i = LBound(items) To UBound(items)
        lstItems.AddItem CStr(items(i))
    Next i
    lstItems.ListIndex = IIf(startAt >= 1 And startAt <= n, startAt - 1, 0)
    t = t + lstItems.Height + 8
    If IsArray(choices) Then
        For i = LBound(choices) To UBound(choices)
            Set o = modModernUI.AddOption(Me, "optChoice" & i, CStr(choices(i)), M, t, W, "choice")
            mChoices.Add o
            o.value = (mChoices.count = IIf(startChoice < 1, 1, startChoice))
            t = t + 18
        Next i
        t = t + 4
    End If
    AddFooter t
    lstItems.TabIndex = 0
End Sub

Private Sub AddFooter(ByVal t As Single)
    Set lblProblem = modModernUI.AddLabel(Me, "lblProblem", "", M, t, W, 14)
    lblProblem.ForeColor = modModernUI.UI_ERROR
    t = t + 18
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "ok", "OK", M + W - 164, t, 78, 22, True)
    mButtons.Add modModernUI.AddFlatButton(Me, Me, "cancel", "Cancel", M + W - 78, t, 78, 22)
    Set cmdEnter = modModernUI.AddEnterButton(Me)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)
    Me.Height = t + 22 + 12 + (Me.Height - Me.InsideHeight)
End Sub

Public Sub OnFlatButton(ByVal key As String)
    If key = "ok" Then Accept Else Me.Hide
End Sub

Private Sub Accept()
    If mIsNumber Then
        If Not modModernUI.ReadNumber(txtAnswer.text, mNumber) Then
            Complain "Please type a number."
            Exit Sub
        End If
        If mWhole And mNumber <> Int(mNumber) Then
            Complain "Please type a whole number."
            Exit Sub
        End If
        If mNotZero And mNumber = 0 Then
            Complain "Zero cannot be used here."
            Exit Sub
        End If
    End If
    mOK = True
    Me.Hide
End Sub

Private Sub Complain(ByVal s As String)
    lblProblem.caption = s
    On Error Resume Next
    txtAnswer.SetFocus
    txtAnswer.SelStart = 0
    txtAnswer.SelLength = Len(txtAnswer.text)
End Sub

Public Property Get ok() As Boolean
    ok = mOK
End Property

Public Property Get TextAnswer() As String
    TextAnswer = txtAnswer.text
End Property

Public Property Get NumberAnswer() As Double
    NumberAnswer = mNumber
End Property

Public Property Get PickAnswer() As Long
    PickAnswer = lstItems.ListIndex + 1
End Property

Public Property Get ChoiceAnswer() As Long
    Dim i As Long
    For i = 1 To mChoices.count
        If mChoices(i).value Then ChoiceAnswer = i
    Next i
End Property

Private Sub cmdEnter_Click()
    Accept
End Sub

Private Sub cmdEscape_Click()
    Me.Hide
End Sub

Private Sub lstItems_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Accept
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then            ' the X: keep the form until modPrompts has read it
        Cancel = True
        Me.Hide
    End If
End Sub
