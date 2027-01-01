VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmXLEdgeAbout 
   Caption         =   "UserForm1"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   OleObjectBlob   =   "frmXLEdgeAbout.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmXLEdgeAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  About XL Edge: name, version and license. Every string comes from modAbout.
'  Controls are created at run time with modModernUI's helpers.
' ----------------------------------------------------------------------------
Private WithEvents cmdEnter As MSForms.CommandButton
Attribute cmdEnter.VB_VarHelpID = -1
Private WithEvents cmdEscape As MSForms.CommandButton
Attribute cmdEscape.VB_VarHelpID = -1
Private mButtons As Collection

Private Const MARGIN_L As Single = 14
Private Const BODY_W   As Single = 408

Private Sub UserForm_Initialize()
    Dim rule As MSForms.label, txtLicense As MSForms.TextBox
    Me.caption = "About " & XLEDGE_NAME
    Me.width = BODY_W + 2 * MARGIN_L + (Me.width - Me.InsideWidth)
    Me.Height = 358 + (Me.Height - Me.InsideHeight)
    modModernUI.StyleForm Me
    Set mButtons = New Collection

    modModernUI.AddLabel Me, "lblTitle", XLEDGE_NAME, MARGIN_L, 10, BODY_W, 24, False, True, 14
    modModernUI.AddLabel Me, "lblVersion", modAbout.VersionString(), MARGIN_L, 36, BODY_W, 14, True
    Set rule = modModernUI.AddLabel(Me, "lblRule", "", MARGIN_L, 58, BODY_W, 1)
    rule.BackStyle = 1
    rule.BackColor = modModernUI.UI_BORDER
    modModernUI.AddLabel Me, "lblLicHdr", "License", MARGIN_L, 68, BODY_W, 14, False, True

    Set txtLicense = modModernUI.AddText(Me, "txtLicense", MARGIN_L, 86, BODY_W, 228)
    With txtLicense
        .Multiline = True
        .WordWrap = True
        .ScrollBars = fmScrollBarsVertical
        ' Locked, not Enabled = False: a locked box still lets the user select and copy the
        ' license text, while a disabled one grays it out and blocks copying.
        .Locked = True
        .TabStop = False
        .text = modAbout.LicenseText()
    End With

    mButtons.Add modModernUI.AddFlatButton(Me, Me, "close", "Close", MARGIN_L + BODY_W - 84, 324, 84, 24, True)
    Set cmdEnter = modModernUI.AddEnterButton(Me)
    Set cmdEscape = modModernUI.AddEscapeButton(Me)

    On Error Resume Next                             ' start at the top; the position is only cosmetic
    txtLicense.SelStart = 0
End Sub

Public Sub OnFlatButton(ByVal key As String)
    Unload Me
End Sub

Private Sub cmdEnter_Click()
    Unload Me
End Sub

Private Sub cmdEscape_Click()
    Unload Me
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub
