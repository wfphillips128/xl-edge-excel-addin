Attribute VB_Name = "modModernUI"
' =============================================================================
' modModernUI - a flat, modern look for forms that build their controls in
' code: one palette, one font, and helpers that add a styled control in one line.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' WHY LABELS FOR BUTTONS. An MSForms CommandButton always draws a raised 3-D
' face. A Label with an opaque background and a hover colour (clsFlatButton)
' looks like a modern flat button. A Label cannot take the keyboard focus, so
' each form also gets an off-screen CommandButton with Cancel = True: Esc still
' closes the form.
'
' Colours are BGR Longs (&H00BBGGRR), the order VBA's RGB() produces.
' =============================================================================
Option Explicit
Option Private Module

Public Const UI_BACK As Long = &HFFFFFF          ' form background, white
Public Const UI_PANEL As Long = &HF8F6F5         ' RGB(245,246,248) panels and lists
Public Const UI_TEXT As Long = &H202020          ' RGB(32,32,32)
Public Const UI_MUTED As Long = &H606060         ' RGB(96,96,96) secondary text
Public Const UI_BORDER As Long = &HD8D3D0        ' RGB(208,211,216)
Public Const UI_ACCENT As Long = &H467321        ' RGB(33,115,70) a green close to Excel's
Public Const UI_ACCENT_HOVER As Long = &H365A18  ' RGB(24,90,54)
Public Const UI_BTN_HOVER As Long = &HECF0EA     ' RGB(234,240,236)
Public Const UI_DISABLED As Long = &HA0A0A0      ' RGB(160,160,160)
Public Const UI_ERROR As Long = &H2B2BC0         ' RGB(192,43,43) what is wrong with an entry
Public Const UI_FONT As String = "Segoe UI"
Public Const UI_FONT_SIZE As Single = 9

Private Const FM_BORDER_SINGLE As Long = 1       ' fmBorderStyleSingle
Private Const FM_EFFECT_FLAT As Long = 0         ' fmSpecialEffectFlat
Private Const FM_STYLE_DROPDOWN_LIST As Long = 2 ' fmStyleDropDownList


' Background and font of a form (pass Me).
Public Sub StyleForm(ByVal frm As Object)
    frm.BackColor = UI_BACK
    frm.Font.name = UI_FONT
    frm.Font.Size = UI_FONT_SIZE
End Sub

' Call just before frm.Show: opens the form in the middle of the Excel window in use.
'
' The forms are set to CenterOwner, which should do this by itself. It does not: VBA finds the
' right Excel window and then pushes the form back onto the PRIMARY monitor, so with Excel on
' another screen every form opened on the wrong one (measured 2026-12-31, two monitors).
' Left and Top of a form and of Application are both in points, so no conversion is needed.
Public Sub CenterOnExcel(ByVal frm As Object)
    Dim x As Double, y As Double
    On Error Resume Next                                    ' a form in the wrong place is still usable
    If Application.WindowState = xlMinimized Then Exit Sub  ' no window to center on: keep CenterOwner
    x = Application.Left + (Application.width - frm.width) / 2
    y = Application.top + (Application.Height - frm.Height) / 2
    ' A form larger than the Excel window: keep its title bar in reach.
    If x < Application.Left Then x = Application.Left
    If y < Application.top Then y = Application.top
    If Err.Number <> 0 Then Exit Sub
    frm.StartUpPosition = 0                                 ' 0 = where Left and Top say
    frm.Left = x
    frm.top = y
End Sub

' Each control gets a font object of its OWN. Controls created in code share one with their
' form, so setting Bold on one label used to make every other control bold as well.
Private Sub StyleFont(ByVal c As Object, Optional ByVal isBold As Boolean, Optional ByVal fontSize As Single = 0)
    Dim f As stdole.StdFont
    Set f = New stdole.StdFont
    f.name = UI_FONT
    f.Size = IIf(fontSize > 0, fontSize, UI_FONT_SIZE)
    f.bold = isBold
    Set c.Font = f
End Sub

' host: the form (Me) or a Frame on it.
Public Function AddLabel(ByVal host As Object, ByVal nm As String, ByVal caption As String, _
                         ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                         Optional ByVal muted As Boolean, Optional ByVal isBold As Boolean, _
                         Optional ByVal fontSize As Single = 0) As MSForms.label
    Dim c As MSForms.label
    Set c = host.Controls.Add("Forms.Label.1", nm, True)
    With c
        .Left = l: .top = t: .width = w: .Height = h
        .caption = caption
        .BackStyle = 0                               ' transparent
        .ForeColor = IIf(muted, UI_MUTED, UI_TEXT)
        .WordWrap = True
    End With
    StyleFont c, isBold, fontSize
    Set AddLabel = c
End Function

Public Function AddText(ByVal host As Object, ByVal nm As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, _
                        Optional ByVal h As Single = 20) As MSForms.TextBox
    Dim c As MSForms.TextBox
    Set c = host.Controls.Add("Forms.TextBox.1", nm, True)
    With c
        .Left = l: .top = t: .width = w: .Height = h
        .SpecialEffect = FM_EFFECT_FLAT
        .BorderStyle = FM_BORDER_SINGLE
        .BorderColor = UI_BORDER
        .ForeColor = UI_TEXT
        .BackColor = UI_BACK
    End With
    StyleFont c
    Set AddText = c
End Function

Public Function AddCombo(ByVal host As Object, ByVal nm As String, _
                         ByVal l As Single, ByVal t As Single, ByVal w As Single, _
                         ByVal items As Variant) As MSForms.ComboBox
    Dim c As MSForms.ComboBox, it As Variant
    Set c = host.Controls.Add("Forms.ComboBox.1", nm, True)
    With c
        .Left = l: .top = t: .width = w: .Height = 20
        .Style = FM_STYLE_DROPDOWN_LIST
        .SpecialEffect = FM_EFFECT_FLAT
        .BorderStyle = FM_BORDER_SINGLE
        .BorderColor = UI_BORDER
        .ForeColor = UI_TEXT
        For Each it In items
            .AddItem CStr(it)
        Next it
    End With
    StyleFont c
    Set AddCombo = c
End Function

Public Function AddCheck(ByVal host As Object, ByVal nm As String, ByVal caption As String, _
                         ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = host.Controls.Add("Forms.CheckBox.1", nm, True)
    With c
        .Left = l: .top = t: .width = w: .Height = 18
        .caption = caption
        .BackStyle = 0
        .ForeColor = UI_TEXT
        .SpecialEffect = FM_EFFECT_FLAT
    End With
    StyleFont c
    Set AddCheck = c
End Function

Public Function AddOption(ByVal host As Object, ByVal nm As String, ByVal caption As String, _
                          ByVal l As Single, ByVal t As Single, ByVal w As Single, _
                          ByVal group As String) As MSForms.OptionButton
    Dim c As MSForms.OptionButton
    Set c = host.Controls.Add("Forms.OptionButton.1", nm, True)
    With c
        .Left = l: .top = t: .width = w: .Height = 18
        .caption = caption
        .GroupName = group
        .BackStyle = 0
        .ForeColor = UI_TEXT
        .SpecialEffect = FM_EFFECT_FLAT
    End With
    StyleFont c
    Set AddOption = c
End Function

' A plain list with a thin border.
Public Function AddList(ByVal host As Object, ByVal nm As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As MSForms.ListBox
    Dim c As MSForms.ListBox
    Set c = host.Controls.Add("Forms.ListBox.1", nm, True)
    With c
        .Left = l: .top = t: .width = w: .Height = h
        .SpecialEffect = FM_EFFECT_FLAT
        .BorderStyle = FM_BORDER_SINGLE
        .BorderColor = UI_BORDER
        .ForeColor = UI_TEXT
        .BackColor = UI_BACK
    End With
    StyleFont c
    Set AddList = c
End Function

' A borderless frame: a page of "tabs", or a tinted panel.
Public Function AddPanel(ByVal host As Object, ByVal nm As String, _
                         ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                         Optional ByVal tinted As Boolean) As MSForms.Frame
    Dim c As MSForms.Frame
    Set c = host.Controls.Add("Forms.Frame.1", nm, True)
    With c
        .Left = l: .top = t: .width = w: .Height = h
        .caption = ""
        .BorderStyle = IIf(tinted, FM_BORDER_SINGLE, 0)
        .BorderColor = UI_BORDER
        .SpecialEffect = FM_EFFECT_FLAT
        .BackColor = IIf(tinted, UI_PANEL, UI_BACK)
    End With
    StyleFont c
    Set AddPanel = c
End Function

' A flat button. form must have Public Sub OnFlatButton(ByVal key As String);
' the button calls it when clicked. Keep the returned object in a Collection on
' the form, or it is destroyed and the button stops working.
Public Function AddFlatButton(ByVal host As Object, ByVal form As Object, ByVal key As String, _
                              ByVal caption As String, ByVal l As Single, ByVal t As Single, _
                              ByVal w As Single, Optional ByVal h As Single = 22, _
                              Optional ByVal primary As Boolean) As clsFlatButton
    Dim lbl As MSForms.label, b As clsFlatButton
    Set lbl = host.Controls.Add("Forms.Label.1", "btn" & key, True)
    With lbl
        .Left = l: .top = t: .width = w: .Height = h
        .caption = caption
        .TextAlign = 2                               ' fmTextAlignCenter
        .WordWrap = False
        .BackStyle = 1                               ' opaque
        .BorderStyle = FM_BORDER_SINGLE
        .SpecialEffect = FM_EFFECT_FLAT
    End With
    StyleFont lbl, primary
    Set b = New clsFlatButton
    b.Init lbl, form, key, primary
    Set AddFlatButton = b
End Function

' An off-screen CommandButton with Cancel = True, so Esc reaches the form's
' cmdEscape_Click even though the visible buttons are labels.
Public Function AddEscapeButton(ByVal frm As Object) As MSForms.CommandButton
    Dim c As MSForms.CommandButton
    Set c = frm.Controls.Add("Forms.CommandButton.1", "cmdEscape", True)
    With c
        .Left = -200: .top = 0: .width = 20: .Height = 20
        .Cancel = True
        .TabStop = False
    End With
    Set AddEscapeButton = c
End Function

' An off-screen CommandButton with Default = True, so Enter reaches the form's cmdEnter_Click.
Public Function AddEnterButton(ByVal frm As Object) As MSForms.CommandButton
    Dim c As MSForms.CommandButton
    Set c = frm.Controls.Add("Forms.CommandButton.1", "cmdEnter", True)
    With c
        .Left = -200: .top = 30: .width = 20: .Height = 20
        .Default = True
        .TabStop = False
    End With
    Set AddEnterButton = c
End Function

' Return every flat button in a collection to its resting colour (call from the
' form's and frames' MouseMove).
Public Sub UnhoverAll(ByVal buttons As Collection)
    Dim b As clsFlatButton
    If buttons Is Nothing Then Exit Sub
    For Each b In buttons
        b.Unhover
    Next b
End Sub

' A number typed in a box, in the user's own format ("0,5" in Europe). False if
' it is not a number.
Public Function ReadNumber(ByVal s As String, ByRef v As Double) As Boolean
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    If Not IsNumeric(s) Then Exit Function
    v = CDbl(s)
    ReadNumber = True
End Function
