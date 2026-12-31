r"""
Import LAMBDA library from Excel file / Import My Settings: the file the user picks may
already be open, share its name with another open workbook, sit in Protected View, be marked
as downloaded, be locked by another program, or carry macros. Each must import completely,
and nothing the user has open may be closed or changed.

    python tools\tests\test_lambda_import.py [built TEST .xlam, default dist-test\main\XL Edge.xlam]
"""
import glob, os, shutil, sys, tempfile, time

import win32con, win32file

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from vbatest import VbaSession                    # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
FAILS = []
NAME = "XL Edge LAMBDA library.xlsx"               # the name every export suggests, so clashes are likely
WRAPPER = '''
Public Function ReadFile(ByVal path As String) As String
    Dim e As Collection, x As Variant
    On Error GoTo Failed
    Set e = modLambdaLib.EntriesFromXlsxFile(path)
    ReadFile = "ok"
    For Each x In e
        ReadFile = ReadFile & vbTab & x(0) & "|" & x(1) & "|" & x(2)
    Next x
    Exit Function
Failed:
    ReadFile = "ERROR " & Err.Number & ": " & Err.Description
End Function
Public Function Export(ByVal path As String) As String
    On Error GoTo Failed
    modLambdaLib.ExportLibraryToXlsx path
    Export = "ok"
    Exit Function
Failed:
    Export = "ERROR " & Err.Number & ": " & Err.Description
End Function
Public Function FastMode() As String
    Dim c As Long, during As Long
    On Error GoTo Failed
    If Workbooks.Count > 0 Then c = Application.Calculation
    AppStateManager.FastModeOn
    If Workbooks.Count > 0 Then during = Application.Calculation
    On Error Resume Next
    Err.Raise 5
    AppStateManager.FastModeOff
    FastMode = "Err kept " & (Err.Number = 5)
    On Error GoTo Failed
    If Workbooks.Count > 0 Then FastMode = FastMode & ", manual " & (during = xlCalculationManual) & ", put back " & (Application.Calculation = c)
    Exit Function
Failed:
    FastMode = "ERROR " & Err.Number & ": " & Err.Description
End Function
Public Function Store(ByVal path As String) As String
    Dim a As Long, u As Long
    On Error GoTo Failed
    AppStateManager.FastModeOn
    Store = modLambdaLib.AddEntriesToLibrary(modLambdaLib.EntriesFromXlsxFile(path), a, u) & " " & a & " " & u
    AppStateManager.FastModeOff
    Exit Function
Failed:
    Store = "ERROR " & Err.Number & ": " & Err.Description
    AppStateManager.FastModeOff
End Function
Public Function Security() As Long
    Security = Application.AutomationSecurity
End Function
'''


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)[:300]) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


def copies():
    return set(glob.glob(os.path.join(os.environ["TEMP"], "XL Edge reading *")))


def main(xlam):
    leftovers = copies()
    with VbaSession(workbook=xlam, watchdog=100) as s:
        m = s.wb.VBProject.VBComponents.Add(1)
        m.Name = "zzTest"
        m.CodeModule.AddFromString(WRAPPER)
        xl = s.xl
        folder = lambda: tempfile.mkdtemp(dir=s.tmp)
        read = lambda p: s.run("zzTest.ReadFile", p)
        names = lambda: [w.Name for w in xl.Workbooks]
        sec = s.run("zzTest.Security")

        src = os.path.join(folder(), NAME)
        check("(no workbook is open yet)", xl.Workbooks.Count == 0, names())
        r = s.run("zzTest.FastMode")
        check("no workbook open: fast mode works", r == "Err kept True", r)
        r = s.run("zzTest.Export", src)
        check("no workbook open: export works", r == "ok", r)
        if r != "ok":                               # an older build: carry on with a workbook open
            xl.Workbooks.Add()
            s.run("zzTest.Export", src)
        want = "ok" + "".join(f"\t{a}|{b}|{c}" for a, b, c in s.run("modSettingsTransfer.TestHook_Lambdas"))
        n = want.count("\t")
        check("closed file: every function, formula and description comes back", n > 0 and read(src) == want, read(src))

        r = s.run("zzTest.Store", src)
        check("no workbook open: import works", r == f"True 0 {n}", r)
        xl.Workbooks.Add()
        r = s.run("zzTest.FastMode")
        check("workbook open: calculation is manual meanwhile, then put back", r == "Err kept True, manual True, put back True", r)

        other = os.path.join(folder(), NAME)       # same name, another folder, different content
        shutil.copyfile(src, other)
        w = xl.Workbooks.Open(other)
        w.Worksheets(1).Range("A2").Value = "fxNotThisOne"
        check("same name open from another folder: the picked file is read", read(src) == want, read(src))
        check("same name open: that workbook stays open, edit kept",
              NAME in names() and w.Worksheets(1).Range("A2").Value == "fxNotThisOne" and not w.Saved)
        w.Close(False)

        w = xl.Workbooks.Open(src)
        w.Worksheets(1).Cells(n + 2, 1).Value = "fxUnsaved"
        w.Worksheets(1).Cells(n + 2, 2).Value = "'=LAMBDA(x,x+1)"
        check("already open with unsaved edits: read as it stands", read(src) == want + "\tfxUnsaved|=LAMBDA(x,x+1)|", read(src))
        check("already open: stays open, edits kept, still unsaved",
              NAME in names() and w.Worksheets(1).Cells(n + 2, 1).Value == "fxUnsaved" and not w.Saved)
        w.Close(False)

        web = os.path.join(folder(), NAME)
        shutil.copyfile(src, web)
        open(web + ":Zone.Identifier", "w").write("[ZoneTransfer]\nZoneId=3\n")
        check("downloaded file", read(web) == want, read(web))
        xl.ProtectedViewWindows.Open(web)
        time.sleep(0.5)
        check("(the file really is in Protected View)", xl.ProtectedViewWindows.Count == 1)
        check("showing in Protected View", read(web) == want, read(web))
        check("the Protected View window stays open", xl.ProtectedViewWindows.Count == 1)
        xl.ProtectedViewWindows(1).Close()

        lock = win32file.CreateFile(src, win32con.GENERIC_READ | win32con.GENERIC_WRITE, win32con.FILE_SHARE_READ,
                                    None, win32con.OPEN_EXISTING, 0, None)
        check("open in another program", read(src) == want, read(src))
        lock.Close()
        os.chmod(src, 0o444)
        check("read-only file", read(src) == want, read(src))
        os.chmod(src, 0o666)

        mac = os.path.join(folder(), "With macros.xlsm")
        w = xl.Workbooks.Open(src)
        w.VBProject.VBComponents("ThisWorkbook").CodeModule.AddFromString(
            "Private Sub Workbook_Open()\nApplication.StatusBar = \"macro ran\"\nEnd Sub")
        w.SaveAs(mac, 52)
        w.Close(False)
        xl.StatusBar = False
        check("a file with macros is read", read(mac) == want, read(mac))
        check("its macros do not run", xl.StatusBar != "macro ran", xl.StatusBar)
        xl.Workbooks.Open(mac).Close(False)        # the control: opened the ordinary way it does run
        check("(the test macro works when opened normally)", xl.StatusBar == "macro ran", xl.StatusBar)
        xl.StatusBar = False

        gone = read(os.path.join(s.tmp, "missing.xlsx"))
        check("a missing file gives a message", gone.startswith("ERROR"), gone)
        check("Excel's macro security is put back", s.run("zzTest.Security") == sec)

        # ---- Import My Settings opens files the same way
        a, b = os.path.join(folder(), "My settings.xlsx"), os.path.join(folder(), "My settings.xlsx")
        s.run("modSettingsTransfer.TestHook_Export", a)
        shutil.copyfile(a, b)
        w = xl.Workbooks.Open(b)
        r = s.run("modSettingsTransfer.TestHook_Import", a)
        check("settings: same name open from another folder", r.startswith("ok"), r)
        r = s.run("modSettingsTransfer.TestHook_Import", b)
        check("settings: already open, and it stays open", r.startswith("ok") and "My settings.xlsx" in names(), r)
        w.Close(False)
        check("no temporary copies left behind", copies() <= leftovers, copies() - leftovers)
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else
                  os.path.join(PROJECT, "dist-test", "main", "XL Edge.xlam")))
