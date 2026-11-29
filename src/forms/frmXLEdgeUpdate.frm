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

Private WithEvents cmdInstall As MSForms.CommandButton
Attribute cmdInstall.VB_VarHelpID = -1
Private WithEvents cmdSkip    As MSForms.CommandButton
Attribute cmdSkip.VB_VarHelpID = -1
Private WithEvents cmdLater   As MSForms.CommandButton
Attribute cmdLater.VB_VarHelpID = -1

Private mChoice As String

Private Const MARGIN_L As Single = 14
Private Const BODY_W   As Single = 448
Private Const BTN_W    As Single = 104
Private Const BTN_H    As Single = 24

Public Property Get choice() As String
    choice = mChoice                       ' "install", "skip", "later" ("" = closed)
End Property

Private Sub UserForm_Initialize()
    Me.width = 476
    Me.Height = 420

    Set lblTitle = Me.Controls.Add("Forms.Label.1", "lblTitle", True)
    With lblTitle
        .Left = MARGIN_L: .top = 12: .width = BODY_W: .Height = 22
        .Font.size = 13
        .Font.bold = True
    End With

    Set lblSub = Me.Controls.Add("Forms.Label.1", "lblSub", True)
    With lblSub
        .Left = MARGIN_L: .top = 36: .width = BODY_W: .Height = 28
        .WordWrap = True
    End With

    Set txtNotes = Me.Controls.Add("Forms.TextBox.1", "txtNotes", True)
    With txtNotes
        .Left = MARGIN_L: .top = 68: .width = BODY_W: .Height = 270
        .Multiline = True
        .WordWrap = True
        .ScrollBars = fmScrollBarsVertical
        .Locked = True                     ' selectable and copyable, not editable
        .TabStop = False
    End With

    Set cmdInstall = AddButton("cmdInstall", "Install now", MARGIN_L + BODY_W - 3 * BTN_W - 16)
    Set cmdSkip = AddButton("cmdSkip", "Skip this version", MARGIN_L + BODY_W - 2 * BTN_W - 8)
    Set cmdLater = AddButton("cmdLater", "Not now", MARGIN_L + BODY_W - BTN_W)
    cmdLater.Cancel = True                 ' Esc = Not now
End Sub

Private Function AddButton(ByVal nm As String, ByVal caption As String, ByVal leftPos As Single) As MSForms.CommandButton
    Dim b As MSForms.CommandButton
    Set b = Me.Controls.Add("Forms.CommandButton.1", nm, True)
    With b
        .caption = caption
        .Left = leftPos: .top = 350: .width = BTN_W: .Height = BTN_H
    End With
    Set AddButton = b
End Function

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
    cmdInstall.Visible = False
    cmdSkip.Visible = False
    cmdLater.caption = "Close"
    cmdLater.Default = True
    ScrollToTop
End Sub

Private Sub ScrollToTop()
    On Error Resume Next
    txtNotes.SelStart = 0
End Sub

Private Sub cmdInstall_Click()
    mChoice = "install"
    Me.Hide
End Sub

Private Sub cmdSkip_Click()
    mChoice = "skip"
    Me.Hide
End Sub

Private Sub cmdLater_Click()
    mChoice = "later"
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then  ' the X button: same as Not now, keep the form for .Choice
        Cancel = True
        mChoice = "later"
        Me.Hide
    End If
End Sub
