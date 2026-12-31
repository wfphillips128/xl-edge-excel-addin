Attribute VB_Name = "modUpdate"
Option Explicit
' Option Private Module: hides this module's procedures from other workbooks' code and from
' the Macros list. It does NOT stop a worksheet formula calling a Public Function (tested), so
' functions that read data or act also check modXLEdgeHelpers.FromCell().
Option Private Module

' ============================================================================
'  modUpdate
'  Checks for a newer XL Edge, installs it beside this one, and -- in the NEW
'  copy -- takes over from the old one (settings carried across, old one
'  unloaded). Modelled on xlide_vbide's updater (MIT, William Smith Edward).
'
'  The rules it keeps, and why:
'   * One fixed address is asked: this edition's GitHub release feed
'     (.../releases/latest/download/xledge-manifest.txt). The manifest only
'     supplies a version, a file name, a size and a SHA-256. The download
'     address is BUILT HERE from the repository and the version, and checked
'     against an allow-list, so a tampered manifest cannot point elsewhere.
'   * The download is checked for its exact size and SHA-256 (modSha256)
'     before it is renamed into place. A mismatch deletes it.
'   * The manifest must name this edition, and a version newer than this one.
'   * Nothing else is started: no helper program, no script. The new add-in is
'     loaded with Excel's own AddIns.Add, and it does the handover itself.
'   * If the new copy's macros do not run (Excel blocked them), the old copy
'     stays in charge and removes the download (rollback).
'   * Checks at most once a day, a few seconds after Excel starts, only when
'     the user is at the keyboard, and never when "Check for XL Edge updates?"
'     is No. An edition with updates switched off never reaches the network.
'  Update state (last check, skipped version) lives in the per-user VBA
'  settings store (SaveSetting), not on the add-in's sheet, so it survives the
'  version change and never clutters the Settings list.
' ============================================================================

Private Const REG_APP      As String = "XL Edge"
Private Const REG_SECTION  As String = "Update"
Private Const MANIFEST     As String = "xledge-manifest.txt"
Private Const NOTES_FILE   As String = "RELEASE-NOTES.md"
Private Const MAX_SIZE     As Long = 52428800          ' 50 MB: anything bigger is not an add-in
Private Const SETTING_KEY  As String = "CHECK_FOR_UPDATES"

Private mTestBase As String       ' test hook: an http://127.0.0.1:<port>/ feed; empty in normal use
Private mTestFolder As String     ' test hook: install into this folder instead of Excel's add-ins folder
Private mTestMode As Boolean      ' test hook: no dialogs; messages go to mLog
Private mLog As String

' ============================================================================
'  Ribbon entry points
' ============================================================================
Public Sub UI_CheckForUpdates()
    CheckForUpdate interactive:=True
End Sub

' ============================================================================
'  Start-up: called from ThisWorkbook.Workbook_Open / Workbook_AddinInstall
' ============================================================================
Public Sub OnAddinOpen()
    On Error Resume Next
    ' Acknowledge, for the copy that installed this one, that our macros run.
    SaveSetting REG_APP, REG_SECTION, "RunningVersion", XLEDGE_VERSION
    ' The rest waits a moment, until whichever code loaded us has finished.
    ' OnTime must be qualified with this file's name: a bare name resolves
    ' against the ACTIVE workbook, not the add-in.
    If Application.UserControl Then
        Application.OnTime Now + TimeSerial(0, 0, 2), "'" & ThisWorkbook.name & "'!modUpdate.AfterOpen"
    End If
End Sub

' Runs once per start-up, two seconds after the add-in loads.
Public Sub AfterOpen()
    On Error Resume Next
    Dim tookOver As Boolean, lastRun As String
    lastRun = GetSetting(REG_APP, REG_SECTION, "LastRunVersion", "")

    tookOver = TakeOverFromOlder()
    DeletePendingOldFiles

    If Not tookOver Then OfferRestoreForManualInstall lastRun

    If tookOver Or (Len(lastRun) > 0 And CompareVersions(XLEDGE_VERSION, lastRun) > 0) Then
        modWhatsNew.ShowWhatsNew
    End If
    SaveSetting REG_APP, REG_SECTION, "LastRunVersion", XLEDGE_VERSION

    If modEdition.UPDATES_ENABLED Then
        Application.OnTime Now + TimeSerial(0, 0, 20), "'" & ThisWorkbook.name & "'!modUpdate.BackgroundCheck"
    End If
End Sub

Public Sub BackgroundCheck()
    On Error Resume Next
    If Not modEdition.UPDATES_ENABLED Then Exit Sub
    If Not CheckingAllowed() Then Exit Sub
    If GetSetting(REG_APP, REG_SECTION, "LastCheck", "") = Format$(Date, "yyyy-mm-dd") Then Exit Sub
    SaveSetting REG_APP, REG_SECTION, "LastCheck", Format$(Date, "yyyy-mm-dd")
    CheckForUpdate interactive:=False
End Sub

' "Check for XL Edge updates?" in Settings. Missing row (older storage) = Yes.
Public Function CheckingAllowed() As Boolean
    CheckingAllowed = AddInStorage.ConstYesNo(SETTING_KEY, True)
End Function

' ============================================================================
'  Check
' ============================================================================
' Returns what happened, for the tests: "disabled", "error: ...", "current",
' "skipped", "newer <ver>" (and in that case the dialog was shown).
Public Function CheckForUpdate(Optional ByVal interactive As Boolean = True) As String
    If TypeName(Application.Caller) = "Range" Then Exit Function   ' never from a worksheet cell
    On Error GoTo Failed
    If Not modEdition.UPDATES_ENABLED Then
        If interactive Then
            Notify "This is the " & modEdition.XLEDGE_EDITION & " edition of XL Edge, version " & XLEDGE_VERSION & "." & _
                   vbCrLf & vbCrLf & "Updates for this edition are distributed by your administrator, " & _
                   "so it does not check for them itself.", vbInformation
        End If
        CheckForUpdate = "disabled"
        Exit Function
    End If

    Dim text As String, m As Object, problem As String
    text = HttpGetText(ManifestUrl())
    Set m = ParseManifest(text, problem)
    If m Is Nothing Then Err.Raise vbObjectError + 600, , problem

    If CompareVersions(m("version"), XLEDGE_VERSION) <= 0 Then
        If interactive Then Notify "XL Edge " & XLEDGE_VERSION & " is the latest version.", vbInformation
        CheckForUpdate = "current"
        Exit Function
    End If
    If Not interactive And GetSetting(REG_APP, REG_SECTION, "SkippedVersion", "") = m("version") Then
        CheckForUpdate = "skipped"
        Exit Function
    End If
    CheckForUpdate = "newer " & m("version")
    If mTestMode Then Exit Function

    Dim notes As String
    notes = ReleaseNotes(m("version"))
    Dim f As frmXLEdgeUpdate
    Set f = New frmXLEdgeUpdate
    f.Prepare XLEDGE_VERSION, m("version"), notes
    modModernUI.CenterOnExcel f
    f.Show vbModal
    Dim choice As String
    choice = f.choice
    Unload f
    Select Case choice
        Case "install": InstallUpdate m
        Case "skip":    SaveSetting REG_APP, REG_SECTION, "SkippedVersion", m("version")
    End Select
    Exit Function

Failed:
    CheckForUpdate = "error: " & Err.description
    SaveSetting REG_APP, REG_SECTION, "LastError", Format$(Now, "yyyy-mm-dd hh:nn") & " " & Err.description
    If interactive Then Notify "XL Edge could not check for updates." & vbCrLf & vbCrLf & Err.description, vbExclamation
End Function

' ============================================================================
'  Install: download, verify, load beside this copy, confirm its macros ran
' ============================================================================
' Returns "installed <path>", or "error: ..." (nothing is left behind on error).
Public Function InstallUpdate(ByVal m As Object) As String
    If TypeName(Application.Caller) = "Range" Then Exit Function   ' never from a worksheet cell
    On Error GoTo Failed
    Dim url As String, folder As String, target As String, partial As String, placed As Boolean
    url = DownloadUrl(m("version"), m("file"))
    If Not AllowedDownload(url) Then Err.Raise vbObjectError + 601, , "The download address is not on this edition's release path."

    folder = InstallFolder()
    target = folder & "XL Edge " & m("version") & ".xlam"
    partial = target & ".partial"

    If Not FileMatches(target, m("size"), m("sha256")) Then
        Dim bytes() As Byte
        bytes = HttpGetBytes(url)
        If UBound(bytes) + 1 <> CLng(m("size")) Then
            Err.Raise vbObjectError + 602, , "The download is " & (UBound(bytes) + 1) & " bytes; the release says " & m("size") & "."
        End If
        WriteBytes partial, bytes
        If modSha256.Sha256File(partial) <> m("sha256") Then
            KillQuietly partial
            Err.Raise vbObjectError + 603, , "The download's SHA-256 does not match the release, so it was deleted."
        End If
        KillQuietly target
        Name partial As target
        placed = True                                    ' this attempt put the file there
    End If

    ' Load it beside this copy. Its Workbook_Open runs now and writes
    ' RunningVersion; its takeover runs two seconds later, after we return.
    SaveSetting REG_APP, REG_SECTION, "RunningVersion", ""
    ' Excel refuses AddIns.Add when no ordinary workbook is open ("Unable to get
    ' the Add property"), which is the case in a blank Excel. Open a scratch
    ' workbook for the moment it takes, then close it.
    Dim scratch As Workbook
    If Workbooks.count = 0 Then Set scratch = Workbooks.Add
    Dim ai As AddIn
    Set ai = Application.AddIns.Add(fileName:=target, CopyFile:=False)
    If Not scratch Is Nothing Then scratch.Close SaveChanges:=False
    ' Excel matches add-in list entries by title. If an entry with this
    ' version's title already points at another file, Add returns THAT entry:
    ' stop rather than load the wrong file.
    If StrComp(ai.FullName, target, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 605, , "Excel's add-in list already has an entry called '" & ai.Title & "' for " & _
                  ai.FullName & ". Untick and remove it in File > Options > Add-ins, then check for updates again."
    End If
    ai.Installed = True
    If GetSetting(REG_APP, REG_SECTION, "RunningVersion", "") <> m("version") Then
        ' Rollback: its macros did not run, so it cannot take over. Stay as we are.
        RollBack ai, target
        Err.Raise vbObjectError + 604, , "XL Edge " & m("version") & " was downloaded and verified, but Excel did not run its macros " & _
                  "(check File > Options > Trust Center > Add-ins). This version stays in place."
    End If
    InstallUpdate = "installed " & target
    If Not mTestMode Then
        Application.StatusBar = "XL Edge " & m("version") & " is installed and is taking over from " & XLEDGE_VERSION & "..."
    End If
    Exit Function

Failed:
    InstallUpdate = "error: " & Err.description
    KillQuietly partial
    If placed Then KillQuietly target                     ' leave nothing behind from a failed attempt
    Notify "XL Edge could not install the update." & vbCrLf & vbCrLf & Err.description, vbExclamation
End Function

' Undo a load that did not confirm. Its own error handling, so the caller's
' Err.Raise afterwards is not swallowed.
Private Sub RollBack(ByVal ai As AddIn, ByVal target As String)
    On Error Resume Next
    ai.Installed = False
    Dim nm As String, wb As Workbook
    nm = Mid$(target, InStrRev(target, "\") + 1)
    Set wb = Workbooks(nm)
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    KillQuietly target
End Sub

' ============================================================================
'  Takeover (runs in the NEW copy)
' ============================================================================
' Finds an older XL Edge of THIS edition that is still loaded, copies its
' settings here (tied out before saving), then unloads it. True if it did.
Public Function TakeOverFromOlder() As Boolean
    If TypeName(Application.Caller) = "Range" Then Exit Function   ' never from a worksheet cell
    On Error GoTo Failed
    Dim ai As AddIn, wb As Workbook, oldVer As String, msg As String, oldPath As String
    For Each ai In Application.AddIns2
        If StrComp(ai.FullName, ThisWorkbook.FullName, vbTextCompare) <> 0 Then
            Set wb = Nothing
            On Error Resume Next
            Set wb = Workbooks(ai.name)
            On Error GoTo Failed
            If Not wb Is Nothing Then
                If IsXLEdge(wb) And SameEdition(wb) Then
                    oldVer = VersionOf(wb)
                    ' An unreadable version is not "older": skip it rather than import its tables.
                    If IsVersionText(oldVer) And CompareVersions(XLEDGE_VERSION, oldVer) > 0 Then
                        If Not modSettingsTransfer.CopySettingsFromAddin(wb, msg) Then
                            Notify "XL Edge " & XLEDGE_VERSION & " could not carry your settings over from " & oldVer & _
                                   ", so both copies are still loaded." & vbCrLf & vbCrLf & msg, vbExclamation
                            Exit Function
                        End If
                        oldPath = wb.FullName
                        UnloadOld ai, wb
                        QueueForDeletion oldPath
                        modFinancial_Standards.CreateShortcuts     ' the old copy removed its keys on unload
                        Notify "XL Edge has been updated from " & oldVer & " to " & XLEDGE_VERSION & "." & _
                               vbCrLf & vbCrLf & msg, vbInformation
                        TakeOverFromOlder = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next ai
    Exit Function
Failed:
    Notify "XL Edge " & XLEDGE_VERSION & " could not finish taking over from the older copy." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, vbExclamation
End Function

Private Sub UnloadOld(ByVal ai As AddIn, ByVal wb As Workbook)
    On Error Resume Next
    Dim nm As String
    nm = wb.name
    If ai.Installed Then ai.Installed = False                ' unticks it; Excel closes it
    Dim still As Workbook
    Set still = Workbooks(nm)
    If Not still Is Nothing Then still.Close SaveChanges:=False
End Sub

' An XL Edge add-in carries the storage sheet with its settings table.
Private Function IsXLEdge(ByVal wb As Workbook) As Boolean
    On Error Resume Next
    Dim lo As ListObject
    Set lo = wb.Worksheets("shtReference").ListObjects("tblConstants")
    IsXLEdge = Not lo Is Nothing
End Function

Private Function VersionOf(ByVal wb As Workbook) As String
    On Error Resume Next
    Dim s As String
    s = Application.Run("'" & wb.name & "'!modAbout.VersionString")    ' "Version 2.41"
    VersionOf = Trim$(Replace(s, "Version", ""))
End Function

' Same edition: a copy from 2.42 on answers EditionName. 2.41 and earlier do
' not, so their edition is recognised by their file name stem instead.
Private Function SameEdition(ByVal wb As Workbook) As Boolean
    On Error Resume Next
    Dim ed As String
    ed = Application.Run("'" & wb.name & "'!modEdition.EditionName")
    If Err.Number = 0 And Len(ed) > 0 Then
        SameEdition = (StrComp(ed, modEdition.XLEDGE_EDITION, vbTextCompare) = 0)
    Else
        SameEdition = IsOurFileName(wb.name)
    End If
End Function

' "XL Edge 2.42.xlam" -> "XL Edge";  "XL Edge.xlam" -> "XL Edge"
' v2.43: hyphens count as spaces, so the release download "XL-Edge-2.42.xlam"
' (GitHub turns spaces in file names into dots, so releases use hyphens) is
' also "XL Edge". Runs of spaces are collapsed to one.
Public Function FileStem(ByVal fileName As String) As String
    Dim s As String, p As Long
    s = fileName
    p = InStrRev(s, ".")
    If p > 0 Then s = Left$(s, p - 1)
    s = Replace(s, "-", " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(s)
    p = InStrRev(s, " ")
    If p > 0 Then
        If IsVersionText(Mid$(s, p + 1)) Then s = Left$(s, p - 1)
    End If
    FileStem = Trim$(s)
End Function

' True when a file name is this edition's, with or without a version, with
' spaces or hyphens. Both sides go through FileStem, so Company's stem
' "XL Edge - Company" matches "XL-Edge-Company-2.42.xlam" too.
Public Function IsOurFileName(ByVal fileName As String) As Boolean
    IsOurFileName = (StrComp(FileStem(fileName), FileStem(modEdition.FILE_STEM), vbTextCompare) = 0)
End Function

' ============================================================================
'  Old-file clean-up and restore offer
' ============================================================================
Private Sub QueueForDeletion(ByVal path As String)
    ' Only files XL Edge itself installs: in this folder or Excel's add-ins
    ' folder, and named like this edition.
    If Not IsOurFileName(Mid$(path, InStrRev(path, "\") + 1)) Then Exit Sub
    Dim q As String
    q = GetSetting(REG_APP, REG_SECTION, "DeleteOnStart", "")
    If InStr(1, "|" & q & "|", "|" & path & "|", vbTextCompare) = 0 Then
        SaveSetting REG_APP, REG_SECTION, "DeleteOnStart", IIf(Len(q) > 0, q & "|", "") & path
    End If
End Sub

Private Sub DeletePendingOldFiles()
    On Error Resume Next
    Dim q As String, items As Variant, i As Long, keep As String, p As String
    q = GetSetting(REG_APP, REG_SECTION, "DeleteOnStart", "")
    If Len(q) = 0 Then Exit Sub
    items = Split(q, "|")
    For i = LBound(items) To UBound(items)
        p = CStr(items(i))
        ' Re-checked at delete time, not only when queued: an .xlam of this
        ' edition, in Excel's add-ins folder or this copy's own folder.
        If StrComp(p, ThisWorkbook.FullName, vbTextCompare) <> 0 And IsOurOldFile(p) Then
            Err.Clear
            If Len(Dir(p)) > 0 Then Kill p
            If Err.Number <> 0 Then keep = keep & IIf(Len(keep) > 0, "|", "") & p   ' still open: next time
        End If
    Next i
    If Len(keep) > 0 Then
        SaveSetting REG_APP, REG_SECTION, "DeleteOnStart", keep
    Else
        DeleteSetting REG_APP, REG_SECTION, "DeleteOnStart"
    End If
End Sub

Private Function IsOurOldFile(ByVal p As String) As Boolean
    Dim folder As String, nm As String
    If Len(p) = 0 Or InStr(p, "\") = 0 Then Exit Function
    folder = Left$(p, InStrRev(p, "\"))
    nm = Mid$(p, InStrRev(p, "\") + 1)
    If LCase$(Right$(nm, 5)) <> ".xlam" Then Exit Function
    If Not IsOurFileName(nm) Then Exit Function
    IsOurOldFile = (StrComp(folder, Application.UserLibraryPath, vbTextCompare) = 0) Or _
                   (StrComp(folder, ThisWorkbook.Path & "\", vbTextCompare) = 0)
End Function

' First run of a newer version that did not take over (installed by hand):
' offer to bring back the settings saved with Export My Settings.
Private Sub OfferRestoreForManualInstall(ByVal lastRun As String)
    On Error Resume Next
    If Len(lastRun) = 0 Then Exit Sub                               ' first ever run: nothing to restore
    If CompareVersions(XLEDGE_VERSION, lastRun) <= 0 Then Exit Sub   ' not an upgrade
    Dim path As String
    path = modSettingsTransfer.DefaultSettingsPath()
    If Len(Dir(path)) = 0 Then Exit Sub
    If mTestMode Then Exit Sub
    If MsgBox("XL Edge " & XLEDGE_VERSION & " is newly installed. Restore the settings, company list and LAMBDA " & _
              "library you exported on " & Format$(FileDateTime(path), "d mmm yyyy") & "?" & vbCrLf & vbCrLf & path, _
              vbQuestion + vbYesNo, "XL Edge") = vbYes Then
        Dim msg As String, ok As Boolean
        ok = modSettingsTransfer.ImportSettingsFrom(path, msg)
        MsgBox msg, IIf(ok, vbInformation, vbExclamation), "XL Edge"
    End If
End Sub

' ============================================================================
'  Manifest, versions, addresses
' ============================================================================
Public Function ManifestUrl() As String
    If Len(mTestBase) > 0 Then
        ManifestUrl = mTestBase & MANIFEST
    Else
        ManifestUrl = "https://github.com/" & modEdition.UPDATE_REPO & "/releases/latest/download/" & MANIFEST
    End If
End Function

Public Function DownloadUrl(ByVal version As String, ByVal fileName As String) As String
    If Len(mTestBase) > 0 Then
        DownloadUrl = mTestBase & "v" & version & "/" & fileName
    Else
        DownloadUrl = "https://github.com/" & modEdition.UPDATE_REPO & "/releases/download/v" & version & "/" & fileName
    End If
End Function

Public Function AllowedDownload(ByVal url As String) As Boolean
    Dim prefix As String
    If Len(mTestBase) > 0 Then
        prefix = mTestBase
    Else
        prefix = "https://github.com/" & modEdition.UPDATE_REPO & "/releases/download/"
    End If
    AllowedDownload = (StrComp(Left$(url, Len(prefix)), prefix, vbBinaryCompare) = 0) _
                      And InStr(url, "..") = 0
End Function

' key=value lines. Returns a Dictionary, or Nothing with the reason in problem.
Public Function ParseManifest(ByVal text As String, ByRef problem As String) As Object
    Dim d As Object, lines As Variant, i As Long, ln As String, p As Long
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    lines = Split(Replace(text, vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = Trim$(CStr(lines(i)))
        p = InStr(ln, "=")
        If p > 1 Then d(Trim$(Left$(ln, p - 1))) = Trim$(Mid$(ln, p + 1))
    Next i
    problem = ""
    If StrComp(d("edition") & "", modEdition.XLEDGE_EDITION, vbTextCompare) <> 0 Then
        problem = "The update is for the '" & d("edition") & "' edition; this is the " & modEdition.XLEDGE_EDITION & " edition."
    ElseIf Not IsVersionText(d("version") & "") Then
        problem = "The update's version '" & d("version") & "' is not a version number."
    ElseIf Not IsSafeFileName(d("file") & "") Then
        problem = "The update's file name '" & d("file") & "' is not allowed."
    ElseIf Not IsWholeNumber(d("size") & "") Then
        problem = "The update's size is missing."
    ElseIf CDbl(d("size")) <= 0 Or CDbl(d("size")) > MAX_SIZE Then
        problem = "The update's size (" & d("size") & " bytes) is not plausible."
    ElseIf Not IsSha256(d("sha256") & "") Then
        problem = "The update has no valid SHA-256."
    End If
    If Len(problem) = 0 Then
        d("sha256") = LCase$(d("sha256"))
        Set ParseManifest = d
    End If
End Function

' -1 / 0 / 1, comparing part by part (2.41 < 2.42 < 2.100). Text that is not a
' version sorts as the oldest thing there is, so it is never "newer".
Public Function CompareVersions(ByVal a As String, ByVal b As String) As Long
    Dim va As Boolean, vb As Boolean
    va = IsVersionText(a): vb = IsVersionText(b)
    If Not va Or Not vb Then
        CompareVersions = IIf(va = vb, 0, IIf(va, 1, -1))
        Exit Function
    End If
    Dim pa As Variant, pb As Variant, i As Long, x As Double, y As Double
    pa = Split(a, "."): pb = Split(b, ".")
    For i = 0 To IIf(UBound(pa) > UBound(pb), UBound(pa), UBound(pb))
        x = 0: y = 0
        If i <= UBound(pa) Then x = CDbl(pa(i))
        If i <= UBound(pb) Then y = CDbl(pb(i))
        If x <> y Then
            CompareVersions = IIf(x > y, 1, -1)
            Exit Function
        End If
    Next i
End Function

Public Function IsVersionText(ByVal s As String) As Boolean
    Dim parts As Variant, i As Long
    If Len(s) = 0 Or Len(s) > 20 Then Exit Function
    parts = Split(s, ".")
    If UBound(parts) < 1 Or UBound(parts) > 3 Then Exit Function
    For i = 0 To UBound(parts)
        If Not IsWholeNumber(CStr(parts(i))) Then Exit Function
    Next i
    IsVersionText = True
End Function

Private Function IsWholeNumber(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Or Len(s) > 9 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    IsWholeNumber = True
End Function

Private Function IsSha256(ByVal s As String) As Boolean
    Dim i As Long, c As String
    If Len(s) <> 64 Then Exit Function
    For i = 1 To 64
        c = LCase$(Mid$(s, i, 1))
        If Not ((c >= "0" And c <= "9") Or (c >= "a" And c <= "f")) Then Exit Function
    Next i
    IsSha256 = True
End Function

' Letters, digits, dot, dash, underscore; ends in .xlam; no path parts.
Private Function IsSafeFileName(ByVal s As String) As Boolean
    Dim i As Long, c As String
    If Len(s) < 6 Or Len(s) > 80 Then Exit Function
    If LCase$(Right$(s, 5)) <> ".xlam" Or InStr(s, "..") > 0 Then Exit Function
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If Not (c Like "[A-Za-z0-9._-]") Then Exit Function
    Next i
    IsSafeFileName = True
End Function

' ============================================================================
'  Network and files
' ============================================================================
Private Function NewRequest(ByVal url As String) As Object
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 10000, 10000, 15000, 60000          ' resolve, connect, send, receive (ms)
    http.Open "GET", url, False
    http.SetRequestHeader "User-Agent", "XL-Edge-updater/" & XLEDGE_VERSION
    Set NewRequest = http
End Function

Private Function HttpGetText(ByVal url As String) As String
    Dim http As Object
    Set http = NewRequest(url)
    http.Send
    If http.Status <> 200 Then Err.Raise vbObjectError + 610, , "The release feed answered HTTP " & http.Status & "."
    If Len(http.responseText) > 65536 Then Err.Raise vbObjectError + 611, , "The release feed answered more than a manifest."
    HttpGetText = http.responseText
End Function

Private Function HttpGetBytes(ByVal url As String) As Byte()
    Dim http As Object
    Set http = NewRequest(url)
    http.Send
    If http.Status <> 200 Then Err.Raise vbObjectError + 612, , "The download answered HTTP " & http.Status & "."
    HttpGetBytes = http.responseBody
End Function

' The release notes shown in the dialog; "" if they cannot be read.
Private Function ReleaseNotes(ByVal version As String) As String
    On Error Resume Next
    Dim url As String, s As String
    url = DownloadUrl(version, NOTES_FILE)
    If AllowedDownload(url) Then s = HttpGetText(url)
    If Len(s) > 6000 Then s = Left$(s, 6000) & vbCrLf & "..."
    ReleaseNotes = s
End Function

Private Sub WriteBytes(ByVal path As String, bytes() As Byte)
    Dim f As Integer
    KillQuietly path
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , bytes
    Close #f
End Sub

Private Function FileMatches(ByVal path As String, ByVal size As String, ByVal sha As String) As Boolean
    On Error Resume Next
    If Len(Dir(path)) = 0 Then Exit Function
    If FileLen(path) <> CLng(size) Then Exit Function
    FileMatches = (modSha256.Sha256File(path) = sha)
End Function

Private Sub KillQuietly(ByVal path As String)
    On Error Resume Next
    If Len(path) > 0 Then If Len(Dir(path)) > 0 Then Kill path
End Sub

' Beside this copy when that folder can be written to, else Excel's add-ins folder.
' Always Excel's own per-user add-ins folder (%APPDATA%\Microsoft\AddIns\):
' never beside this copy, which might be on a shared folder other people can
' write to between the hash check and the load. Tests may redirect it.
Private Function InstallFolder() As String
    If Len(mTestFolder) > 0 Then
        InstallFolder = mTestFolder
    Else
        InstallFolder = Application.UserLibraryPath
    End If
End Function

' ============================================================================
'  Messages, and the hooks the tests use
' ============================================================================
Private Sub Notify(ByVal msg As String, ByVal icon As VbMsgBoxStyle)
    If mTestMode Then
        mLog = mLog & msg & vbLf
    Else
        MsgBox msg, icon, "XL Edge"
    End If
End Sub

'#TEST-HOOKS-BEGIN  (tools\build.py removes everything down to #TEST-HOOKS-END
'                    from release builds; only builds made with XLEDGE_TESTS=1 keep it)

' Tests only. Switches dialogs off and, optionally, points the updater at a
' feed on this PC: exactly http://127.0.0.1:<digits>/ and nothing else (no
' user-info "@host" trick, no path).
Public Function TestHook_Begin(Optional ByVal base As String = "") As String
    If TypeName(Application.Caller) = "Range" Then Exit Function
    If Len(base) > 0 Then
        Dim port As String
        port = Mid$(base, 18, Len(base) - 18)
        If Left$(base, 17) <> "http://127.0.0.1:" Or Right$(base, 1) <> "/" Or Len(port) = 0 _
           Or Len(port) > 5 Or port Like "*[!0-9]*" Then
            TestHook_Begin = "refused"
            Exit Function
        End If
    End If
    mTestMode = True
    mLog = ""
    mTestBase = base
    TestHook_Begin = "ok"
End Function
'#TEST-HOOKS-END

' For Copy Support Info: the updater's state, one item per line.
Public Function StateText() As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim s As String
    s = "Updates enabled in this edition: " & IIf(modEdition.UPDATES_ENABLED, "yes", "no") & vbCrLf
    If modEdition.UPDATES_ENABLED Then
        s = s & "Check for XL Edge updates? setting: " & IIf(CheckingAllowed(), "Yes", "No") & vbCrLf
        s = s & "Release feed: " & ManifestUrl() & vbCrLf
        s = s & "Last check: " & GetSetting(REG_APP, REG_SECTION, "LastCheck", "never") & vbCrLf
        s = s & "Skipped version: " & GetSetting(REG_APP, REG_SECTION, "SkippedVersion", "none") & vbCrLf
        s = s & "Last update error: " & GetSetting(REG_APP, REG_SECTION, "LastError", "none") & vbCrLf
    End If
    s = s & "Last version run: " & GetSetting(REG_APP, REG_SECTION, "LastRunVersion", "unknown") & vbCrLf
    StateText = s
End Function

' Copy Support Info / Uninstall: forget the updater's per-user state.
Public Sub ForgetState()
    On Error Resume Next
    DeleteSetting REG_APP, REG_SECTION
End Sub

' Copy Support Info: can the release feed be reached right now? (Main only.)
Public Function FeedReachable() As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    On Error GoTo Failed
    Dim http As Object
    Set http = NewRequest(ManifestUrl())
    http.Send
    FeedReachable = "HTTP " & http.Status
    Exit Function
Failed:
    FeedReachable = "not reachable (" & Err.description & ")"
End Function

Public Function InTestMode() As Boolean
    InTestMode = mTestMode
End Function

'#TEST-HOOKS-BEGIN

Public Function TestHook_Log() As String
    TestHook_Log = mLog
End Function

Public Function TestHook_SetFolder(ByVal folder As String) As String
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    mTestFolder = folder
    TestHook_SetFolder = "ok"
End Function

Public Function TestHook_Install(ByVal manifestText As String) As String
    Dim problem As String, m As Object
    Set m = ParseManifest(manifestText, problem)
    If m Is Nothing Then
        TestHook_Install = "error: " & problem
    Else
        TestHook_Install = InstallUpdate(m)
    End If
End Function
'#TEST-HOOKS-END
