Attribute VB_Name = "modSettingsTransfer"
Option Explicit
' Option Private Module: hides this module's procedures from other workbooks' code and from
' the Macros list. It does NOT stop a worksheet formula calling a Public Function (tested), so
' functions that read data or act also check modXLEdgeHelpers.FromCell().
Option Private Module

' ============================================================================
'  modSettingsTransfer
'  Moves a user's own settings -- tblConstants values, the company list and
'  the LAMBDA library -- into this copy of XL Edge, from either
'    * an older XL Edge that is still loaded (the update handover), or
'    * a settings file written by Export My Settings (a manual install).
'
'  Why it exists: those tables live inside the add-in file, so installing a new
'  version would otherwise replace them with the shipping defaults.
'
'  Everything is written through AddInStorage (the only module allowed to write
'  the storage sheet), then READ BACK and compared before anything is saved --
'  a tie-out, so a partial copy is reported instead of silently kept.
' ============================================================================

Private Const SHEET_ABOUT     As String = "About"
Private Const SHEET_SETTINGS  As String = "Settings"
Private Const SHEET_COMPANIES As String = "Companies"
Private Const SHEET_LAMBDAS   As String = "LAMBDAs"
Private Const SETTINGS_FILE   As String = "XL Edge settings.xlsx"

' ----------------------------------------------------------------------------
'  Ribbon entry points
' ----------------------------------------------------------------------------
Public Sub UI_ExportMySettings()
    Dim target As Variant
    EnsureFolder SettingsFolder()
    target = Application.GetSaveAsFilename(InitialFileName:=DefaultSettingsPath(), _
                 FileFilter:="Excel workbook (*.xlsx),*.xlsx", Title:="Export XL Edge settings")
    If VarType(target) = vbBoolean Then Exit Sub            ' Cancel
    Dim msg As String
    If ExportSettingsTo(CStr(target), msg) Then
        MsgBox msg, vbInformation, "Export XL Edge settings"
    Else
        MsgBox msg, vbExclamation, "Export XL Edge settings"
    End If
End Sub

Public Sub UI_ImportMySettings()
    Dim source As Variant
    source = Application.GetOpenFilename(FileFilter:="Excel workbook (*.xlsx),*.xlsx", _
                                         Title:="Import XL Edge settings")
    If VarType(source) = vbBoolean Then Exit Sub
    If MsgBox("Replace this copy's settings, company list and LAMBDA library with the ones in" & _
              vbCrLf & CStr(source) & "?", vbQuestion + vbYesNo, "Import XL Edge settings") <> vbYes Then Exit Sub
    Dim msg As String, ok As Boolean
    ok = ImportSettingsFrom(CStr(source), msg)
    MsgBox msg, IIf(ok, vbInformation, vbExclamation), "Import XL Edge settings"
End Sub

' ----------------------------------------------------------------------------
'  Locations
' ----------------------------------------------------------------------------

' %APPDATA%\XL Edge\  -- worked out from Excel's own add-ins folder
' (%APPDATA%\Microsoft\AddIns\), so no environment variable has to be read.
Public Function SettingsFolder() As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    Dim p As String
    p = Application.UserLibraryPath                      ' ...\AppData\Roaming\Microsoft\AddIns\
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    p = Left$(p, InStrRev(p, "\") - 1)                   ' ...\Microsoft
    p = Left$(p, InStrRev(p, "\") - 1)                   ' ...\Roaming
    SettingsFolder = p & "\XL Edge\"
End Function

Public Function DefaultSettingsPath() As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    DefaultSettingsPath = SettingsFolder() & SETTINGS_FILE
End Function

Private Sub EnsureFolder(ByVal folder As String)
    On Error Resume Next
    If Len(Dir(folder, vbDirectory)) = 0 Then MkDir folder
End Sub

' ----------------------------------------------------------------------------
'  Export
' ----------------------------------------------------------------------------
Public Function ExportSettingsTo(ByVal path As String, ByRef msg As String) As Boolean
    If TypeName(Application.Caller) = "Range" Then Exit Function   ' never from a worksheet cell
    On Error GoTo Failed
    Dim keys As Variant, consts As Collection, companies As Variant, lambdas As Collection
    Set consts = CurrentConstants()
    companies = AddInStorage.CompanyList()
    Set lambdas = AddInStorage.LambdaAll()

    Dim wasUpdating As Boolean
    wasUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Dim wb As Workbook, ws As Worksheet, r As Long, item As Variant
    Set wb = Workbooks.Add
    Do While wb.Worksheets.count < 4
        wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.count)
    Loop
    wb.Worksheets(1).name = SHEET_ABOUT
    wb.Worksheets(2).name = SHEET_SETTINGS
    wb.Worksheets(3).name = SHEET_COMPANIES
    wb.Worksheets(4).name = SHEET_LAMBDAS

    With wb.Worksheets(SHEET_ABOUT)
        .Range("A1:B1").value = Array("XL Edge settings export", "")
        .Range("A2:B2").value = Array("Edition", modEdition.XLEDGE_EDITION)
        .Range("A3:B3").value = Array("Version", XLEDGE_VERSION)
        .Range("A4").value = "Exported"
        .Range("B4").value = Now
        .Range("B4").NumberFormat = "yyyy-mm-dd hh:mm"
        .Range("A6").value = "Import this file with XL Edge > Settings > Updates & Support > Import My Settings."
    End With

    Set ws = wb.Worksheets(SHEET_SETTINGS)
    ws.Range("A1:B1").value = Array("Constants", "Value")
    r = 2
    For Each item In consts
        ws.Cells(r, 1).value = item(0)
        If VarType(item(1)) = vbString Then ws.Cells(r, 2).NumberFormat = "@"
        ws.Cells(r, 2).value = item(1)
        If VarType(item(1)) = vbDate Then ws.Cells(r, 2).NumberFormat = "yyyy-mm-dd"
        r = r + 1
    Next item

    Set ws = wb.Worksheets(SHEET_COMPANIES)
    ws.Range("A1").value = "Company"
    If AddInStorage.HasItems(companies) Then
        Dim i As Long
        For i = LBound(companies) To UBound(companies)
            ws.Cells(i - LBound(companies) + 2, 1).value = companies(i)
        Next i
    End If

    Set ws = wb.Worksheets(SHEET_LAMBDAS)
    ws.Range("A1:C1").value = Array("Function", "Formula", "Description")
    ws.Range("A:C").NumberFormat = "@"                   ' "=LAMBDA(...)" must stay text, not become a formula
    r = 2
    For Each item In lambdas
        ws.Cells(r, 1).value = item(0)
        ws.Cells(r, 2).value = item(1)
        ws.Cells(r, 3).value = item(2)
        r = r + 1
    Next item

    Application.DisplayAlerts = False
    wb.SaveAs fileName:=path, FileFormat:=51             ' xlOpenXMLWorkbook (.xlsx)
    Application.DisplayAlerts = True
    wb.Close SaveChanges:=False
    Application.ScreenUpdating = wasUpdating

    msg = "Exported " & consts.count & " settings, " & CountOf(companies) & " companies and " & _
          lambdas.count & " LAMBDAs to:" & vbCrLf & path
    ExportSettingsTo = True
    Exit Function

Failed:
    msg = "The settings could not be exported." & vbCrLf & "Error " & Err.Number & ": " & Err.description
    On Error Resume Next
    Application.DisplayAlerts = True
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True
End Function

' ----------------------------------------------------------------------------
'  Import from an exported file
' ----------------------------------------------------------------------------
Public Function ImportSettingsFrom(ByVal path As String, ByRef msg As String) As Boolean
    If TypeName(Application.Caller) = "Range" Then Exit Function   ' never from a worksheet cell
    On Error GoTo Failed
    Dim wb As Workbook, mustClose As Boolean
    ' Only a plain .xlsx, and opened with macros forced off: a workbook opened by
    ' code otherwise runs its own Workbook_Open, and skips Protected View.
    If LCase$(Right$(path, 5)) <> ".xlsx" Then
        msg = "Only an .xlsx settings export can be imported."
        Exit Function
    End If
    Application.ScreenUpdating = False
    Set wb = modXLEdgeHelpers.OpenToRead(path, mustClose)          ' macros off, and never closes a workbook of the user's
    If Not HasSheet(wb, SHEET_SETTINGS) Or Not HasSheet(wb, SHEET_COMPANIES) Or Not HasSheet(wb, SHEET_LAMBDAS) Then
        modXLEdgeHelpers.CloseAfterReading wb, mustClose
        Application.ScreenUpdating = True
        msg = "That file is not an XL Edge settings export (it needs Settings, Companies and LAMBDAs sheets)."
        Exit Function
    End If

    Dim consts As Collection, companies As Variant, lambdas As Collection
    Set consts = ReadPairs(wb.Worksheets(SHEET_SETTINGS))
    companies = ReadColumn(wb.Worksheets(SHEET_COMPANIES))
    Set lambdas = ReadLambdas(wb.Worksheets(SHEET_LAMBDAS))
    modXLEdgeHelpers.CloseAfterReading wb, mustClose
    Set wb = Nothing
    Application.ScreenUpdating = True

    ImportSettingsFrom = ApplySettings(consts, companies, lambdas, msg)
    Exit Function

Failed:
    msg = "The settings could not be imported." & vbCrLf & "Error " & Err.Number & ": " & Err.description
    On Error Resume Next
    modXLEdgeHelpers.CloseAfterReading wb, mustClose
    Application.ScreenUpdating = True
End Function

' ----------------------------------------------------------------------------
'  Copy from another (older) XL Edge that is loaded right now
' ----------------------------------------------------------------------------
Public Function CopySettingsFromAddin(ByVal src As Workbook, ByRef msg As String) As Boolean
    If TypeName(Application.Caller) = "Range" Then Exit Function   ' never from a worksheet cell
    On Error GoTo Failed
    Dim ws As Worksheet
    Set ws = src.Worksheets("shtReference")
    Dim consts As Collection, companies As Variant, lambdas As Collection
    Set consts = ReadPairs(Nothing, ws.ListObjects("tblConstants"))
    companies = ReadColumn(Nothing, ws.ListObjects("tblCompany"))
    Set lambdas = ReadLambdas(Nothing, ws.ListObjects("tblAlonzoChurch"))
    CopySettingsFromAddin = ApplySettings(consts, companies, lambdas, msg)
    Exit Function
Failed:
    msg = "The settings could not be read from " & src.name & "." & vbCrLf & _
          "Error " & Err.Number & ": " & Err.description
End Function

' ----------------------------------------------------------------------------
'  Write, read back, compare, then save
' ----------------------------------------------------------------------------
Public Function ApplySettings(ByVal consts As Collection, ByVal companies As Variant, _
                             ByVal lambdas As Collection, ByRef msg As String) As Boolean
    If TypeName(Application.Caller) = "Range" Then Exit Function   ' never from a worksheet cell
    On Error GoTo Failed
    Dim item As Variant, applied As Long, skipped As Long, mismatch As String
    modShortcuts.NoteKeysInUse                       ' before the chosen keys change

    ' Settings: only keys this version knows. A key the old version had but this
    ' one dropped is skipped; a key that is new in this version keeps its default.
    For Each item In consts
        If AddInStorage.SetConstant(CStr(item(0)), item(1)) Then
            applied = applied + 1
        Else
            skipped = skipped + 1
        End If
    Next item
    If AddInStorage.HasItems(companies) Then
        If Not AddInStorage.SetCompanyList(companies) Then
            msg = "The company list could not be written: " & AddInStorage.LastError
            Exit Function
        End If
    End If
    If Not AddInStorage.WriteLambdaBlock(lambdas) Then
        msg = "The LAMBDA library could not be written: " & AddInStorage.LastError
        Exit Function
    End If

    ' ---- tie-out: read everything back and compare with what was supplied
    AddInStorage.InvalidateCache
    For Each item In consts
        If AddInStorage.HasConstant(CStr(item(0))) Then
            If CStr(AddInStorage.ConstantValue(CStr(item(0)))) <> CStr(item(1)) Then
                mismatch = mismatch & vbCrLf & "  setting " & item(0)
            End If
        End If
    Next item
    If AddInStorage.HasItems(companies) Then
        If CountOf(AddInStorage.CompanyList()) <> CountOf(companies) Then
            mismatch = mismatch & vbCrLf & "  company list (" & CountOf(AddInStorage.CompanyList()) & _
                       " stored, " & CountOf(companies) & " supplied)"
        End If
    End If
    If AddInStorage.LambdaCount() <> lambdas.count Then
        mismatch = mismatch & vbCrLf & "  LAMBDA library (" & AddInStorage.LambdaCount() & " stored, " & _
                   lambdas.count & " supplied)"
    Else
        Dim stored As Collection, i As Long
        Set stored = AddInStorage.LambdaAll()
        For i = 1 To lambdas.count
            If stored(i)(0) <> lambdas(i)(0) Or stored(i)(1) <> lambdas(i)(1) Or stored(i)(2) <> lambdas(i)(2) Then
                mismatch = mismatch & vbCrLf & "  LAMBDA " & lambdas(i)(0)
            End If
        Next i
    End If
    If Len(mismatch) > 0 Then
        msg = "The copy did not tie out, so it was not saved:" & mismatch
        Exit Function
    End If

    AddInStorage.SaveStorage
    modFinancial_Standards.CreateShortcuts           ' the keys just brought in, straight away
    msg = "Carried over " & applied & " settings, " & CountOf(companies) & " companies and " & _
          lambdas.count & " LAMBDAs." & IIf(skipped > 0, " (" & skipped & " setting(s) not used by this version were skipped.)", "")
    ApplySettings = True
    Exit Function

Failed:
    msg = "The settings could not be applied." & vbCrLf & "Error " & Err.Number & ": " & Err.description
End Function

' ----------------------------------------------------------------------------
'  Readers. Each takes either an export sheet or a storage table.
' ----------------------------------------------------------------------------
Private Function CurrentConstants() As Collection
    Dim out As New Collection, keys As Variant, i As Long
    keys = AddInStorage.ConstantKeys()
    If AddInStorage.HasItems(keys) Then
        For i = LBound(keys) To UBound(keys)
            out.Add Array(CStr(keys(i)), AddInStorage.ConstantValue(CStr(keys(i))))
        Next i
    End If
    Set CurrentConstants = out
End Function

Private Function BodyOf(ByVal ws As Worksheet, ByVal lo As ListObject, ByVal nCols As Long) As Variant
    ' 2-D array of the data rows (no header), or Empty when there are none.
    Dim rng As Range
    If Not lo Is Nothing Then
        If lo.DataBodyRange Is Nothing Then Exit Function
        Set rng = lo.DataBodyRange
    Else
        Dim lastRow As Long
        lastRow = ws.Cells(ws.rows.count, 1).End(xlUp).row
        If lastRow < 2 Then Exit Function
        Set rng = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, nCols))
    End If
    If rng.Cells.count = 1 Then
        Dim one(1 To 1, 1 To 1) As Variant
        one(1, 1) = rng.value
        BodyOf = one
    Else
        BodyOf = rng.value
    End If
End Function

Private Function ReadPairs(ByVal ws As Worksheet, Optional ByVal lo As ListObject) As Collection
    Dim out As New Collection, data As Variant, i As Long
    data = BodyOf(ws, lo, 2)
    If Not IsEmpty(data) Then
        For i = 1 To UBound(data, 1)
            If Len(Trim$(CStr(data(i, 1) & ""))) > 0 Then out.Add Array(Trim$(CStr(data(i, 1))), data(i, 2))
        Next i
    End If
    Set ReadPairs = out
End Function

Private Function ReadColumn(ByVal ws As Worksheet, Optional ByVal lo As ListObject) As Variant
    Dim data As Variant, i As Long, n As Long, out() As Variant
    data = BodyOf(ws, lo, 1)
    If IsEmpty(data) Then
        ReadColumn = Array()
        Exit Function
    End If
    ReDim out(1 To UBound(data, 1))
    For i = 1 To UBound(data, 1)
        If Len(Trim$(CStr(data(i, 1) & ""))) > 0 Then
            n = n + 1
            out(n) = Trim$(CStr(data(i, 1)))
        End If
    Next i
    If n = 0 Then
        ReadColumn = Array()
    Else
        ReDim Preserve out(1 To n)
        ReadColumn = out
    End If
End Function

Private Function ReadLambdas(ByVal ws As Worksheet, Optional ByVal lo As ListObject) As Collection
    Dim out As New Collection, data As Variant, i As Long
    data = BodyOf(ws, lo, 3)
    If Not IsEmpty(data) Then
        For i = 1 To UBound(data, 1)
            If Len(Trim$(CStr(data(i, 1) & ""))) > 0 Then
                out.Add Array(Trim$(CStr(data(i, 1))), CStr(data(i, 2) & ""), CStr(data(i, 3) & ""))
            End If
        Next i
    End If
    Set ReadLambdas = out
End Function

Private Function HasSheet(ByVal wb As Workbook, ByVal name As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(name)
    HasSheet = Not ws Is Nothing
End Function

Private Function CountOf(ByVal arr As Variant) As Long
    If AddInStorage.HasItems(arr) Then CountOf = UBound(arr) - LBound(arr) + 1
End Function

'#TEST-HOOKS-BEGIN  (removed from release builds by tools\build.py)
' ----------------------------------------------------------------------------
'  Hooks for tools\tests\test_settings_transfer.py (no dialogs)
' ----------------------------------------------------------------------------
Public Function TestHook_Export(ByVal path As String) As Boolean
    Dim msg As String
    TestHook_Export = ExportSettingsTo(path, msg)
End Function

Public Function TestHook_Import(ByVal path As String) As String
    Dim msg As String
    If ImportSettingsFrom(path, msg) Then
        TestHook_Import = "ok: " & msg
    Else
        TestHook_Import = "error: " & msg
    End If
End Function

' The LAMBDA library as a 2-D array (name, formula, description) - easy to read from a test.
Public Function TestHook_Lambdas() As Variant
    Dim all As Collection, out() As Variant, i As Long
    Set all = AddInStorage.LambdaAll()
    If all.count = 0 Then
        TestHook_Lambdas = Array()
        Exit Function
    End If
    ReDim out(1 To all.count, 1 To 3)
    For i = 1 To all.count
        out(i, 1) = all(i)(0): out(i, 2) = all(i)(1): out(i, 3) = all(i)(2)
    Next i
    TestHook_Lambdas = out
End Function
'#TEST-HOOKS-END
