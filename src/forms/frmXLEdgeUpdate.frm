VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmXLEdgeUpdate
   Caption         =   "XL Edge update"
   ClientHeight    =   3040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   4580
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmXLEdgeUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ----------------------------------------------------------------------------
'  Two uses, one layout:
'    Prepare       - "A newer XL Edge is available": the release notes and
'                    Install now / Skip this version / Not now.
'    PrepareNotes  - "What's new": the notes and Close.
'  Controls are created at run time (see frmXLEdgeAbout for why), so the form
'  needs no designer file. The caller reads .Choice after Show returns, then
'  unloads the form; the buttons only Hide it, so .Choice survives.
' ----------------------------------------------------------------------------
Private lblTitle As MSForms.label
Private lblSub   As MSForms.label
Private txtNotes As MSForms.TextBox
Private btnInstall As clsFlatButton
Private btnSkip    As clsFlatButton
Private btnLater   As clsFlatButton
Private mButtons   As Collection
Private WithEvents cmdEnter  As MSForms.CommandButton     ' only on What's new: Enter must never install
Attribute cmdEnter.VB_VarHelpID = -1
Private WithEvents cmdEscape As MSForms.CommandButton
Attribute cmdEscape.VB_VarHelpID = -1

Private mChoice As String

Private Const MARGIN_L As Single = 14
Private Const BODY_W   As Single = 448
Private Const BTN_W    As Single = 104
Private Const BTN_T    As Single = 350

Public Property Get choice() As String
    choice = mChoice                       ' "install", "skip", "later" ("" = closed)
End Property

Private Sub UserForm_Initialize()
    Me.width = BODY_W + 2 * MARGIN_L + (Me.width - Me.InsideWidth)
    Me.Height = BTN_T + 24 + 12 + (Me.Height - Me.InsideHeight)
    modModernUI.StyleForm Me
    Set mButtons = New Collection

    Set lblTitle = modModernUI.AddLabel(Me, "lblTitle", "", MARGIN_L, 10, BODY_W, 24, False, True, 13)
    Set lblSub = modModernUI.AddLabel(Me, "lblSub", "", MARGIN_L, 36, BODY_W, 28, True)
    Set txtNotes = modModernUI.AddText(Me, "txtNotes", MARGIN_L, 68, BODY_W, 270)
    With txtNotes
        .Multiline = True
        .WordWrap = True
        .ScrollBars = fmScrollBarsVertical
        .Locked = True                     ' selectable and copyable, not editable
        .TabStop = False
    End With

    Set btnInstall = modModernUI.AddFlatButton(Me, Me, "install", "Install now", MARGIN_L + BODY_W - 3 * BTN_W - 16, BTN_T, BTN_W, 24, True)
    Set btnSkip = modModernUI.AddFlatButton(Me, Me, "skip", "Skip this version", MARGIN_L + BODY_W - 2 * BTN_W - 8, BTN_T, BTN_W, 24)
    Set btnLater = modModernUI.AddFlatButton(Me, Me, "later", "Not now", MARGIN_L + BODY_W - BTN_W, BTN_T, BTN_W, 24)
    mButtons.Add btnInstall
    mButtons.Add btnSkip
    mButtons.Add btnLater
    Set cmdEscape = modModernUI.AddEscapeButton(Me)        ' Esc = Not now
End Sub

' A newer version is available.
Public Sub Prepare(ByVal currentVersion As String, ByVal newVersion As String, ByVal notes As String)
    Me.caption = "XL Edge update"
    lblTitle.caption = "XL Edge " & newVersion & " is available"
    lblSub.caption = "You have " & currentVersion & ". Install now downloads it from the XL Edge releases page, " & _
                     "checks its SHA-256, and loads it beside this copy; your settings are carried over."
    txtNotes.text = IIf(Len(notes) > 0, notes, "(The release notes could not be read. They are on the releases page.)")
    ScrollToTop
End Sub

' What's new: notes and a single Close button.
Public Sub PrepareNotes(ByVal title As String, ByVal notes As String)
    Me.caption = title
    lblTitle.caption = title
    lblSub.caption = ""
    txtNotes.top = 40
    txtNotes.Height = 298
    txtNotes.text = notes
    btnInstall.LabelControl.Visible = False
    btnSkip.LabelControl.Visible = False
    btnLater.LabelControl.caption = "Close"
    Set cmdEnter = modModernUI.AddEnterButton(Me)
    ScrollToTop
End Sub

Private Sub ScrollToTop()
    On Error Resume Next
    txtNotes.SelStart = 0
End Sub

Public Sub OnFlatButton(ByVal key As String)
    mChoice = key                          ' the buttons' keys are the choices
    Me.Hide
End Sub

Private Sub cmdEnter_Click()
    OnFlatButton "later"
End Sub

Private Sub cmdEscape_Click()
    OnFlatButton "later"
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    modModernUI.UnhoverAll mButtons
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then  ' the X button: same as Not now, keep the form for .Choice
        Cancel = True
        mChoice = "later"
        Me.Hide
    End If
End Sub
