Attribute VB_Name = "modSupport"
Option Explicit
' Option Private Module: hides this module's procedures from other workbooks' code and from
' the Macros list. It does NOT stop a worksheet formula calling a Public Function (tested), so
' functions that read data or act also check modXLEdgeHelpers.FromCell().
Option Private Module

' ============================================================================
'  modSupport
'  Copy Support Info: everything someone helping you needs, in one block of
'  text, shown and copied to the clipboard. It contains no workbook data, no
'  settings values and no company names - only versions, paths and switches.
'
'  Uninstall XL Edge: hands Excel's keys back, optionally forgets XL Edge's
'  saved state, and unticks the add-in.
'  Inspired by xlide_vbide's self-check and uninstaller (MIT).
' ============================================================================

Public Sub UI_CopySupportInfo()
    Dim s As String
    s = SupportInfoText(True)
    On Error Resume Next
    With CreateObject("htmlfile")                    ' the clipboard, without a reference or an API
        .parentWindow.clipboardData.setData "text", s
    End With
    On Error GoTo 0
    Dim f As frmXLEdgeUpdate
    Set f = New frmXLEdgeUpdate
    f.PrepareNotes "XL Edge support info (copied to the clipboard)", s
    modModernUI.CenterOnExcel f
    f.Show vbModal
    Unload f
End Sub

Public Function SupportInfoText(Optional ByVal probeNetwork As Boolean = False) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim s As String
    s = "XL Edge " & XLEDGE_VERSION & " (" & modEdition.XLEDGE_EDITION & " edition)" & vbCrLf
    s = s & "Monte Carlo library bundled: " & MC_LIBRARY_VERSION & vbCrLf
    s = s & "Excel: " & Application.Version & " build " & Application.Build & ", " & OfficeBitness() & vbCrLf
    s = s & "Windows: " & Application.OperatingSystem & vbCrLf
    s = s & "Add-in file: " & ThisWorkbook.FullName & vbCrLf
    s = s & "Excel add-ins folder: " & Application.UserLibraryPath & vbCrLf
    s = s & "Access to the VBA project object model: " & VbomAccess() & vbCrLf
    s = s & "Keyboard shortcuts: " & IIf(modFinancial_Standards.XLEdgeShortcutsActive(), _
            "XL Edge's, with Ctrl-Shift: " & modShortcuts.ShortcutsInUse(), "Excel's own") & vbCrLf
    s = s & "Settings export file: " & IIf(Len(Dir(modSettingsTransfer.DefaultSettingsPath())) > 0, _
                                          modSettingsTransfer.DefaultSettingsPath(), "none") & vbCrLf
    s = s & modUpdate.StateText()
    If probeNetwork And modEdition.UPDATES_ENABLED Then
        s = s & "Release feed reachable now: " & modUpdate.FeedReachable() & vbCrLf
    End If
    s = s & "Collected: " & Format$(Now, "yyyy-mm-dd hh:nn")
    SupportInfoText = s
End Function

Private Function OfficeBitness() As String
#If Win64 Then
    OfficeBitness = "64-bit Office"
#Else
    OfficeBitness = "32-bit Office"
#End If
End Function

' Only reports whether access is on. XL Edge itself does not need it.
Private Function VbomAccess() As String
    On Error Resume Next
    Dim nm As String
    nm = ThisWorkbook.VBProject.name
    VbomAccess = IIf(Err.Number = 0, "allowed", "not allowed (normal; XL Edge does not need it)")
End Function

' ----------------------------------------------------------------------------
'  Uninstall
' ----------------------------------------------------------------------------
Public Sub UI_UninstallXLEdge()
    If MsgBox("Uninstall XL Edge?" & vbCrLf & vbCrLf & _
              "This gives Excel's keyboard shortcuts back and unloads XL Edge. The add-in file stays where it is: " & _
              ThisWorkbook.FullName & vbCrLf & vbCrLf & "Your workbooks are not changed.", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Uninstall XL Edge") <> vbYes Then Exit Sub

    Dim forget As VbMsgBoxResult
    forget = MsgBox("Also forget XL Edge's saved state on this PC (update check history and the settings export in " & _
                    modSettingsTransfer.SettingsFolder() & ")?" & vbCrLf & vbCrLf & _
                    "Choose No to keep them, for example if you will reinstall.", _
                    vbQuestion + vbYesNoCancel + vbDefaultButton2, "Uninstall XL Edge")
    If forget = vbCancel Then Exit Sub

    modFinancial_Standards.DeleteShortcuts
    If forget = vbYes Then
        modUpdate.ForgetState
        On Error Resume Next
        Dim p As String
        p = modSettingsTransfer.DefaultSettingsPath()
        If Len(Dir(p)) > 0 Then Kill p
        RmDir modSettingsTransfer.SettingsFolder()       ' only if now empty
        On Error GoTo 0
    End If

    MsgBox "XL Edge is now unloaded. To use it again: File > Options > Add-ins > Go, and tick XL Edge.", _
           vbInformation, "Uninstall XL Edge"
    ' Last statement: unticking the add-in closes this very file.
    Dim ai As AddIn
    For Each ai In Application.AddIns
        If StrComp(ai.FullName, ThisWorkbook.FullName, vbTextCompare) = 0 Then
            ai.Installed = False
            Exit Sub
        End If
    Next ai
    ThisWorkbook.Close SaveChanges:=False                ' opened directly, not as an installed add-in
End Sub
