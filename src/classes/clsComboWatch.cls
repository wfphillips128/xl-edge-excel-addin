VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsComboWatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' =============================================================================
' clsComboWatch - tells a form that one of its drop-downs changed.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' VBA has no arrays of WithEvents variables, so a row of ten drop-downs would need ten
' variables and ten event procedures. Instead each drop-down gets one of these, and all
' of them call the form's  Public Sub OnComboChange(ByVal key As String).
' Keep the object in a Collection on the form, or it stops listening.
' =============================================================================
Option Explicit

Private WithEvents mCombo As MSForms.ComboBox
Attribute mCombo.VB_VarHelpID = -1
Private mHost As Object
Private mKey As String

Public Sub Watch(ByVal cbo As MSForms.ComboBox, ByVal host As Object, ByVal key As String)
    Set mCombo = cbo
    Set mHost = host
    mKey = key
End Sub

Private Sub mCombo_Change()
    CallByName mHost, "OnComboChange", VbMethod, mKey
End Sub
