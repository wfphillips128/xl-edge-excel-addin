VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFlatButton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' =============================================================================
' clsFlatButton - a Label that behaves like a flat button: a hover colour, a
' disabled look, and a click that calls the form's OnFlatButton(key).
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
' Created by modModernUI.AddFlatButton; see the notes there.
' =============================================================================
Option Explicit

Private WithEvents mLabel As MSForms.label
Attribute mLabel.VB_VarHelpID = -1
Private mHost As Object
Private mKey As String
Private mPrimary As Boolean
Private mEnabled As Boolean
Private mHot As Boolean

Public Sub Init(ByVal lbl As MSForms.label, ByVal host As Object, ByVal key As String, ByVal primary As Boolean)
    Set mLabel = lbl
    Set mHost = host
    mKey = key
    mPrimary = primary
    mEnabled = True
    Paint
End Sub

Public Property Get key() As String
    key = mKey
End Property

Public Property Get LabelControl() As MSForms.label
    Set LabelControl = mLabel
End Property

Public Property Get Enabled() As Boolean
    Enabled = mEnabled
End Property

Public Property Let Enabled(ByVal v As Boolean)
    mEnabled = v
    mHot = False
    Paint
End Property

Public Sub Unhover()
    If mHot Then
        mHot = False
        Paint
    End If
End Sub

Private Sub Paint()
    If mLabel Is Nothing Then Exit Sub
    If mPrimary Then
        mLabel.BackColor = IIf(mHot, modModernUI.UI_ACCENT_HOVER, IIf(mEnabled, modModernUI.UI_ACCENT, modModernUI.UI_DISABLED))
        mLabel.BorderColor = mLabel.BackColor
        mLabel.ForeColor = modModernUI.UI_BACK
    Else
        mLabel.BackColor = IIf(mHot, modModernUI.UI_BTN_HOVER, modModernUI.UI_BACK)
        mLabel.BorderColor = IIf(mHot, modModernUI.UI_ACCENT, modModernUI.UI_BORDER)
        mLabel.ForeColor = IIf(mEnabled, modModernUI.UI_TEXT, modModernUI.UI_DISABLED)
    End If
End Sub

Private Sub mLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mEnabled And Not mHot Then
        mHot = True
        Paint
    End If
End Sub

Private Sub mLabel_Click()
    If mEnabled Then CallByName mHost, "OnFlatButton", VbMethod, mKey
End Sub
