r"""
A real Ctrl+Z, pressed in a visible Excel. Not part of run_tests.py: it opens an Excel window in front for
about 20 seconds and types into it, so leave the keyboard alone while it runs. No key is ever sent unless
that window is in front. Excel's Undo cannot be started by code (Application.Undo skips OnUndo entries).

    python tools\tests\undo_keys.py [built TEST .xlam]
"""
import sys, time
import pythoncom, win32api, win32gui
from macrotest import CommandSession, check, finish

CTRL, SHIFT, ESC, ENTER = 0x11, 0x10, 0x1B, 0x0D


def main(xlam=None):
    with CommandSession(xlam, watchdog=90) as s:
        xl, ws = s.xl, s.ws
        hwnd = xl.Hwnd                      # asked once: Excel answers nothing while a cell is being typed in

        def idle(sec=0.7):
            t = time.time()
            while time.time() - t < sec:
                pythoncom.PumpWaitingMessages()
                time.sleep(0.05)

        def keys(*vk):
            if win32gui.GetForegroundWindow() != hwnd:
                win32api.keybd_event(0x12, 0, 0, 0); win32gui.SetForegroundWindow(hwnd); win32api.keybd_event(0x12, 0, 2, 0)
                idle(0.4)
                if win32gui.GetForegroundWindow() == hwnd:
                    win32api.keybd_event(ESC, 0, 0, 0); win32api.keybd_event(ESC, 0, 2, 0); idle(0.3)
            if win32gui.GetForegroundWindow() != hwnd:
                raise SystemExit("Excel is not in front; no keys sent. Run it again.")
            for k in vk:
                win32api.keybd_event(k, 0, 0, 0)
            for k in reversed(vk):
                win32api.keybd_event(k, 0, 2, 0)
            idle()

        def undo():
            keys(CTRL, ord("Z"))

        xl.Visible = True
        ws.Activate(); idle(1)
        ws.Range("A1:A3").Value = ((1,), (2,), (3,))
        s.go("MultiplyBy1000", "A1:A3"); idle(0.3)
        check("the command ran", ws.Range("A3").Value == 3000)
        undo()
        check("Ctrl+Z takes back a command", [r[0] for r in ws.Range("A1:A3").Value] == [1, 2, 3], ws.Range("A1:A3").Value)
        s.go("MultiplyBy1000", "A1:A3"); s.go("ChangeSumToSubTotal", "A1:A3"); s.boxes(); idle(0.3)
        undo()
        check("Ctrl+Z still works after a command that changed nothing", ws.Range("A3").Value == 3, ws.Range("A3").Value)
        s.go("MultiplyBy1000", "A1:A3"); ws.Range("C5").Select(); idle(0.3)
        keys(ord("7")); keys(ENTER)
        check("typed a 7 afterwards", ws.Range("C5").Value == 7, ws.Range("C5").Value)
        undo()
        check("first Ctrl+Z takes back the typing only", ws.Range("C5").Value is None and ws.Range("A3").Value == 3000, (ws.Range("C5").Value, ws.Range("A3").Value))
        undo()
        check("second Ctrl+Z takes back the command", ws.Range("A3").Value == 3, ws.Range("A3").Value)
        s.run("modFinancial_Standards.CreateShortcuts")
        ws.Range("A1:A3").Select(); idle(0.3)
        f0 = ws.Range("A1").NumberFormat
        keys(CTRL, SHIFT, ord("1")); keys(CTRL, SHIFT, ord("1")); f1 = ws.Range("A1").NumberFormat
        undo()
        check("Ctrl-Shift-1 twice, then one Ctrl+Z", f1 != f0 and ws.Range("A1").NumberFormat == f0, (f0, f1, ws.Range("A1").NumberFormat))
        check("no messages on the way", not s.boxes())
        s.run("modFinancial_Standards.DeleteShortcuts")
    return finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else None))
