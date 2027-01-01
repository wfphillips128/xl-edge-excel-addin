Attribute VB_Name = "modPrompts"
' =============================================================================
' modPrompts - asks the user for one thing: some text, a number, or a pick from a list.
' Copyright (c) 2026 W Phillips, edgewisedata.com. MIT License.
'
' Each function shows frmPrompt and returns True for OK, False for Cancel, Esc or the X.
' The answer comes back in the last ByRef argument, so a typed 0 or an empty text can
' never be mistaken for Cancel (InputBox returned the same thing for both).
'
'     If Not modPrompts.AskNumber(TITLE_TXT, "Multiply by:", "", factor) Then Exit Sub
' =============================================================================
Option Explicit
Option Private Module

Public Function AskText(ByVal title As String, ByVal prompt As String, ByVal startWith As String, _
                        ByRef answer As String, Optional ByVal note As String) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim f As frmPrompt
    Set f = New frmPrompt
    f.SetUpText title, prompt, startWith, note, False
    modModernUI.CenterOnExcel f
    f.Show vbModal
    If f.ok Then
        answer = f.TextAnswer
        AskText = True
    End If
    Unload f
End Function

Public Function AskNumber(ByVal title As String, ByVal prompt As String, ByVal startWith As String, _
                          ByRef answer As Double, Optional ByVal note As String, _
                          Optional ByVal wholeOnly As Boolean, Optional ByVal notZero As Boolean) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim f As frmPrompt
    Set f = New frmPrompt
    f.SetUpText title, prompt, startWith, note, True, wholeOnly, notZero
    modModernUI.CenterOnExcel f
    f.Show vbModal
    If f.ok Then
        answer = f.NumberAnswer
        AskNumber = True
    End If
    Unload f
End Function

' items and choices are arrays of text; picked and choice count from 1. choices (two or three
' option buttons under the list, such as the cells to work on) may be left out.
Public Function AskChoice(ByVal title As String, ByVal prompt As String, ByVal items As Variant, _
                          ByRef picked As Long, Optional ByVal choices As Variant, _
                          Optional ByRef choice As Long) As Boolean
    If modXLEdgeHelpers.FromCell() Then Exit Function
    Dim f As frmPrompt
    Set f = New frmPrompt
    f.SetUpList title, prompt, items, picked, choices, choice
    modModernUI.CenterOnExcel f
    f.Show vbModal
    If f.ok Then
        picked = f.PickAnswer
        choice = f.ChoiceAnswer
        AskChoice = True
    End If
    Unload f
End Function
