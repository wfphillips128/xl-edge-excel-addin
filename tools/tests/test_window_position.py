r"""
XL Edge's windows must open over the Excel window in use, on whichever monitor that is.
Every form is opened and measured, and the source is checked so that a new form cannot be
shown without modModernUI.CenterOnExcel. With one monitor only the centering is tested.

A test Excel is visible for some seconds while this runs.

    python tools\tests\test_window_position.py [built TEST .xlam, default dist-test\main\XL Edge.xlam]
"""
import ctypes
ctypes.windll.shcore.SetProcessDpiAwareness(2)     # real pixels; must come before any window call
import glob, os, re, sys, threading, time          # noqa: E402

import win32api, win32con, win32gui, win32process  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from vbatest import VbaSession, SRC                # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
FAILS = []
FORMS = sorted(os.path.splitext(os.path.basename(p))[0] for p in glob.glob(os.path.join(SRC, "forms", "*.frm")))
LAUNCH = {"About": "modAbout.LaunchAbout", "What's New": "modWhatsNew.ShowWhatsNew", "Settings": "modSettingsUI.LaunchSettings",
          "Support info": "modSupport.UI_CopySupportInfo", "Formula Problems": "modProblems.UI_ShowFormulaProblems",
          "Workbook Analysis": "modWorkbookAnalysis.UI_ShowWorkbookAnalysis", "Model Map": "modModelMap.UI_ShowModelMap",
          "Reconcile Two Lists": "modReconcile.UI_ReconcileLists"}
WRAPPER = ("Public Sub ShowForm(ByVal n As String)\nDim f As Object\nSelect Case n\n"
           + "".join(f'Case "{f}": Set f = New {f}\n' for f in FORMS)
           + "End Select\nmodModernUI.CenterOnExcel f\nf.Show vbModeless\nEnd Sub\n")


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


def static():
    """A procedure that creates a form with New must also center it."""
    missing = []
    for path in glob.glob(os.path.join(SRC, "modules", "*.bas")) + glob.glob(os.path.join(SRC, "forms", "*.frm")):
        text = open(path, encoding="utf-8").read()
        for proc in re.split(r"(?m)^(?=(?:Public |Private )?(?:Sub|Function) )", text):
            if "TestHook_" in proc.split("(")[0]:         # loads forms to test them, never shows them
                continue
            for var in re.findall(r"(?m)^[^'\n]*Set (\w+) = New frm\w+", proc):
                if not re.search(rf"(?m)^[^'\n]*CenterOnExcel {var}\b", proc):
                    missing.append(f"{os.path.basename(path)}: {proc.split('(')[0].split()[-1]}")
    check("source: every form is centered where it is created", not missing, missing)


def watch(pids, stop, found):
    """Note where each new form opened, then close it (a modal form blocks Excel until then)."""
    seen = set()

    def look(h, _):
        if h not in seen and win32gui.IsWindowVisible(h) and win32process.GetWindowThreadProcessId(h)[1] in pids:
            cls = win32gui.GetClassName(h)
            if cls.startswith("Thunder") or cls == "#32770":
                time.sleep(0.3)
                seen.add(h)
                found.append((win32gui.GetWindowRect(h), win32gui.GetWindowText(h)))
                win32gui.PostMessage(h, win32con.WM_SYSCOMMAND, win32con.SC_CLOSE, 0)      # its X, as a user would
        return True
    while not stop.is_set():
        try:
            win32gui.EnumWindows(look, None)
        except Exception:
            pass
        time.sleep(0.05)


def main(xlam):
    static()
    screens = sorted((m[2] for m in win32api.EnumDisplayMonitors()), key=lambda r: (r[0] != 0 or r[1] != 0, r))
    with VbaSession(workbook=xlam, watchdog=110) as s:
        m = s.wb.VBProject.VBComponents.Add(1)
        m.Name = "zzTest"
        m.CodeModule.AddFromString(WRAPPER)
        xl, found, stop = s.xl, [], threading.Event()
        xl.Visible = True
        threading.Thread(target=watch, args=(s.pids, stop, found), daemon=True).start()
        wb = xl.Workbooks.Add()
        wb.Worksheets(1).Range("A1:B3").Formula = "=ROW()"

        def measure(name, call, excel):
            found.clear()
            s.run(*call)
            t0 = time.time()
            while not found and time.time() - t0 < 4:
                time.sleep(0.05)
            time.sleep(0.2)
            if not found:
                return f"{name}: did not open"
            f, e = found[0][0], win32gui.GetWindowRect(excel)
            dx = (f[0] + f[2]) / 2 - (e[0] + e[2]) / 2
            dy = (f[1] + f[3]) / 2 - (e[1] + e[3]) / 2
            same = win32api.MonitorFromRect(f) == win32api.MonitorFromRect(e)
            tall = f[3] - f[1] > e[3] - e[1] or f[2] - f[0] > e[2] - e[0]
            return None if same and (tall or (abs(dx) <= 20 and abs(dy) <= 20)) else \
                f"{name}: {'same' if same else 'OTHER'} monitor, off center by {dx:.0f},{dy:.0f}"

        for k, (l, t, r, b) in enumerate(screens):
            where = "primary monitor" if k == 0 else f"monitor {k + 1}"
            w = xl.ActiveWindow
            xl.WindowState = -4143
            wide, high = r - l, b - t
            win32gui.MoveWindow(w.Hwnd, l + wide // 8, t + high // 20, wide * 3 // 5, high * 4 // 5, True)
            time.sleep(0.5)
            bad = [x for x in (measure(n, (p,), w.Hwnd) for n, p in LAUNCH.items()) if x]
            check(f"{where}: {len(LAUNCH)} windows opened by their own commands", not bad, bad)
            bad = [x for x in (measure(n, ("zzTest.ShowForm", n), w.Hwnd) for n in FORMS) if x]
            check(f"{where}: all {len(FORMS)} forms", not bad, bad)
        wb.Close(False)
        bad = [x for x in (measure(n, (LAUNCH[n],), xl.Hwnd) for n in ("About", "What's New", "Settings")) if x]
        check("no workbook open", not bad, bad)
        stop.set()
        if len(screens) == 1:
            print("  (one monitor: opening on another monitor was not tested)")
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else
                  os.path.join(PROJECT, "dist-test", "main", "XL Edge.xlam")))
