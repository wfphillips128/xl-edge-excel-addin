r"""
Test harness: load chosen source modules into a throwaway Excel and call VBA.

    from vbatest import VbaSession
    with VbaSession(["modules/modSha256.bas"]) as s:
        s.compiled                      # True when Debug > Compile succeeded
        s.run("modSha256.Sha256File", path)

Or open a BUILT add-in (a copy of it) and call into it:
    with VbaSession(workbook=r"..\dist\main\XL Edge.xlam") as s: ...

Its own hidden Excel, macros enabled, killed by a watchdog if it hangs, and only
that Excel process is closed. Nothing of yours is opened or changed.
"""
import os, shutil, subprocess, sys, tempfile, threading, time

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
SRC = os.path.join(REPO, "src")
sys.path.insert(0, HERE)
from build import to_cp1252, document_body      # noqa: E402  the build's own import rules


def _pids():
    out = subprocess.run(["powershell", "-NoProfile", "-Command",
                          "(Get-Process EXCEL -ErrorAction SilentlyContinue).Id"], capture_output=True, text=True).stdout
    return {int(x) for x in out.split()}


class VbaSession:
    def __init__(self, modules=(), workbook=None, watchdog=300, extra_code=None, keep_name=False):
        self.modules, self.workbook, self.watchdog, self.extra_code = list(modules), workbook, watchdog, extra_code
        self.keep_name = keep_name          # open the copy under the file's own name (tests that rely on it)

    def open_copy(self, path, keep_name=True):
        """Open a copy of another workbook / add-in in the same Excel; returns the Workbook."""
        folder = tempfile.mkdtemp(dir=self.tmp)
        dest = os.path.join(folder, os.path.basename(path) if keep_name else "copy-" + os.path.basename(path))
        shutil.copy2(path, dest)
        return self.xl.Workbooks.Open(dest)

    def __enter__(self):
        import pythoncom
        import win32com.client as win32
        pythoncom.CoInitialize()
        self.tmp = tempfile.mkdtemp(prefix="xle-vbatest-")
        before = _pids()
        self.xl = win32.DispatchEx("Excel.Application")
        self.pids = _pids() - before
        self._done = False
        threading.Thread(target=self._dog, daemon=True).start()
        self.xl.Visible = False
        self.xl.DisplayAlerts = False
        if self.workbook:
            name = os.path.basename(self.workbook) if self.keep_name else "vbatest-" + os.path.basename(self.workbook)
            path = os.path.join(self.tmp, name)
            shutil.copy2(self.workbook, path)
            self.wb = self.xl.Workbooks.Open(path)
        else:
            self.wb = self.xl.Workbooks.Add()
            vbp = self.wb.VBProject
            for rel in self.modules:
                src = os.path.join(SRC, rel)
                staged = os.path.join(self.tmp, os.path.basename(src))
                to_cp1252(src, staged)
                vbp.VBComponents.Import(staged)
            if self.extra_code:
                m = vbp.VBComponents.Add(1)
                m.Name = "zzTest"
                m.CodeModule.AddFromString(self.extra_code)
            path = os.path.join(self.tmp, "vbatest.xlsm")
            self.wb.SaveAs(path, FileFormat=52)
        self.xl.VBE.ActiveVBProject = self.wb.VBProject
        ctl = self.xl.VBE.CommandBars.FindControl(Type=1, Id=578)      # Debug > Compile
        if ctl.Enabled:                                                # greyed out = already compiled
            ctl.Execute()
        self.compiled = not self.xl.VBE.CommandBars.FindControl(Type=1, Id=578).Enabled
        return self

    def run(self, proc, *args):
        for _ in range(80):
            try:
                return self.xl.Run(f"'{self.wb.Name}'!{proc}", *args)
            except Exception as e:                      # Excel busy: retry
                if getattr(e, "args", [None])[0] not in (-2147418111, -2147417846):
                    raise
                time.sleep(0.25)
        raise RuntimeError("Excel stayed busy")

    def _dog(self):
        t0 = time.time()
        while time.time() - t0 < self.watchdog:
            if self._done:
                return
            time.sleep(1)
        print(f"   WATCHDOG: test Excel busy after {self.watchdog}s - closing it", flush=True)
        self._kill()

    def _kill(self):
        for pid in self.pids:
            subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True)

    def __exit__(self, *exc):
        import pythoncom
        self._done = True
        try:
            for b in list(self.xl.Workbooks):
                b.Close(False)
            self.xl.Quit()
        except Exception:
            pass
        time.sleep(1)
        self._kill()
        pythoncom.CoUninitialize()
        shutil.rmtree(self.tmp, ignore_errors=True)
        return False
