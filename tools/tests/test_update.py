r"""
End-to-end test of the updater against a release feed served on 127.0.0.1.

    python tools\tests\test_update.py <old .xlam (e.g. dist\main\XL Edge.xlam)> <newer .xlam built with XLEDGE_TEST_VERSION>

What it proves (each line PASS/FAIL):
  rules     - test hook refuses a non-loopback feed; version comparison; file stems;
              the download allow-list; bad manifests (wrong edition, bad hash, unsafe
              file name, zero size) are refused and leave no file behind
  check     - a newer release is offered; the same version is "current"
  corrupt   - a download whose SHA-256 differs is deleted, nothing installed
  rollback  - when the new copy does not confirm it ran, it is unloaded and deleted
  takeover  - the new copy is installed beside the old one, carries over changed
              settings, company list and LAMBDA library (tied out), and unloads the old
Registry: AddIns.Add writes to Excel's add-in list. This test snapshots
HKCU\...\Excel\Add-in Manager, ...\Excel\Options (OPEN entries) and XL Edge's own
settings key first, and restores them exactly at the end, pass or fail.
"""
import functools, hashlib, http.server, os, shutil, socketserver, sys, tempfile, threading, time, winreg

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from vbatest import VbaSession                    # noqa: E402

FAILS = []
OFFICE = r"Software\Microsoft\Office\16.0\Excel"
KEYS = [OFFICE + r"\Add-in Manager", OFFICE + r"\Options", r"Software\VB and VBA Program Settings\XL Edge\Update"]


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


# ---------------------------------------------------------------- registry snapshot
def snapshot():
    snap = {}
    for k in KEYS:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, k) as h:
                vals, i = {}, 0
                while True:
                    try:
                        n, v, t = winreg.EnumValue(h, i)
                        vals[n] = (v, t)
                        i += 1
                    except OSError:
                        break
                snap[k] = vals
        except FileNotFoundError:
            snap[k] = None
    return snap


def restore(snap):
    for k, vals in snap.items():
        try:
            h = winreg.OpenKey(winreg.HKEY_CURRENT_USER, k, 0, winreg.KEY_ALL_ACCESS)
        except FileNotFoundError:
            continue
        with h:
            now, i = [], 0
            while True:
                try:
                    now.append(winreg.EnumValue(h, i)[0])
                    i += 1
                except OSError:
                    break
            for n in now:
                if vals is None or n not in vals:
                    winreg.DeleteValue(h, n)
            for n, (v, t) in (vals or {}).items():
                winreg.SetValueEx(h, n, 0, t, v)
        if vals is None:
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, k)
            except OSError:
                pass


# ---------------------------------------------------------------- local feed
def serve(folder):
    handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=folder)
    class Quiet(http.server.SimpleHTTPRequestHandler):
        def log_message(self, *a):
            pass
    handler = functools.partial(Quiet, directory=folder)
    srv = socketserver.TCPServer(("127.0.0.1", 0), handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv, f"http://127.0.0.1:{srv.server_address[1]}/"


def manifest(version, file, size, sha, edition="Main"):
    return f"edition={edition}\nversion={version}\nfile={file}\nsize={size}\nsha256={sha}\n"


def main(old_xlam, new_xlam):
    snap = snapshot()
    feed = tempfile.mkdtemp(prefix="xle-feed-")
    newname = "XL-Edge-2.44.xlam"
    os.makedirs(os.path.join(feed, "v2.44"))
    shutil.copy2(new_xlam, os.path.join(feed, "v2.44", newname))
    open(os.path.join(feed, "v2.44", "RELEASE-NOTES.md"), "w").write("Test notes for 2.44")
    data = open(new_xlam, "rb").read()
    size, sha = len(data), hashlib.sha256(data).hexdigest()
    good = manifest("2.44", newname, size, sha)
    open(os.path.join(feed, "xledge-manifest.txt"), "w", newline="\n").write(good)
    srv, base = serve(feed)
    new_wb = "XL Edge 2.44.xlam"
    try:
        with VbaSession(workbook=old_xlam) as s:
            folder = os.path.dirname(s.wb.FullName)
            target = os.path.join(folder, new_wb)
            r = lambda proc, *a: s.run("modUpdate." + proc, *a)

            # ---------------- rules
            check("test hook refuses a feed that is not 127.0.0.1", r("TestHook_Begin", "http://example.com/") == "refused")
            check("test hook refuses the user-info trick (127.0.0.1:80@evil.example)",
                  r("TestHook_Begin", "http://127.0.0.1:80@evil.example/") == "refused")
            check("test hook accepts the loopback feed", r("TestHook_Begin", base) == "ok")
            r("TestHook_SetFolder", folder)              # install into this test's temp folder, never AddIns
            cmp = [r("CompareVersions", a, b) for a, b in
                   [("2.42", "2.41"), ("2.41", "2.42"), ("2.100", "2.42"), ("2.42", "2.42.0"), ("x", "2.42")]]
            check("versions compare part by part (2.100 > 2.42; junk is oldest)", cmp == [1, -1, 1, 0, -1], cmp)
            stems = [r("FileStem", n) for n in ("XL Edge 2.42.xlam", "XL Edge.xlam", "XL Edge - Other.xlam",
                                                 "XL-Edge-2.42.xlam", "XL-Edge-Company-2.42.xlam")]
            check("file stems (hyphens count as spaces)",
                  stems == ["XL Edge", "XL Edge", "XL Edge Other", "XL Edge", "XL Edge Company"], stems)
            ours = [r("IsOurFileName", n) for n in ("XL Edge 2.42.xlam", "XL-Edge-2.42.xlam", "XL Edge.xlam",
                                                     "XL-Edge-Company-2.42.xlam", "Other.xlam")]
            check("this edition's own file names, hyphens or spaces", ours == [True, True, True, False, False], ours)
            allow = [r("AllowedDownload", u) for u in
                     (base + "v2.44/" + newname, "http://127.0.0.1:1/v2.44/x.xlam", base + "v2.44/../x.xlam")]
            check("allow-list: feed path yes, other port no, '..' no", allow == [True, False, False], allow)
            for label, text in [("wrong edition", manifest("2.44", newname, size, sha, edition="Other")),
                                ("bad SHA-256", manifest("2.44", newname, size, "abc")),
                                ("unsafe file name", manifest("2.44", r"..\evil.xlam", size, sha)),
                                ("zero size", manifest("2.44", newname, 0, sha))]:
                out = r("TestHook_Install", text)
                check(f"manifest with {label} is refused", out.startswith("error:") and not os.path.exists(target), out)

            # ---------------- check
            check("a newer release is offered", r("CheckForUpdate", False) == "newer 2.44")
            open(os.path.join(feed, "xledge-manifest.txt"), "w", newline="\n").write(manifest("2.43", newname, size, sha))
            same = r("CheckForUpdate", False)
            check("the same version is reported current", same == "current", same)
            open(os.path.join(feed, "xledge-manifest.txt"), "w", newline="\n").write(good)

            # ---------------- corrupt download
            wrong = hashlib.sha256(b"not the file").hexdigest()
            out = r("TestHook_Install", manifest("2.44", newname, size, wrong))
            check("a download with the wrong SHA-256 is deleted", "SHA-256 does not match" in out
                  and not os.path.exists(target) and not os.path.exists(target + ".partial"), out)

            # ---------------- rollback: the loaded copy reports a different version
            out = r("TestHook_Install", manifest("2.45", newname, size, sha).replace("v2.44", "v2.45"))
            # the 2.45 path does not exist on the feed, so serve the file there too
            if "HTTP 404" in out:
                os.makedirs(os.path.join(feed, "v2.45"), exist_ok=True)
                shutil.copy2(new_xlam, os.path.join(feed, "v2.45", newname))
                out = r("TestHook_Install", manifest("2.45", newname, size, sha))
            target44 = os.path.join(folder, "XL Edge 2.45.xlam")
            check("rollback: a copy that does not confirm is unloaded and deleted",
                  "did not run its macros" in out and not os.path.exists(target44), out)
            # That scenario left an add-in list entry titled "XL Edge 2.44" pointing at the
            # deleted 2.45 file. The code refuses to reuse it (next check); then put the
            # registry back so the takeover scenario starts clean.
            out = r("TestHook_Install", good)
            check("an add-in list entry for another file with the same title is refused",
                  "already has an entry" in out and not os.path.exists(target), out)
        # Excel keeps its add-in list in memory, so the takeover scenario gets a
        # fresh Excel after the registry is put back.
        restore(snap)
        with VbaSession(workbook=old_xlam) as s:
            folder = os.path.dirname(s.wb.FullName)
            target = os.path.join(folder, new_wb)
            r = lambda proc, *a: s.run("modUpdate." + proc, *a)
            r("TestHook_Begin", base)
            r("TestHook_SetFolder", folder)
            # ---------------- takeover
            s.run("AddInStorage.SetConstant", "DEFAULT_ROW_HEIGHT", 21)
            s.run("AddInStorage.SetConstant", "myFooter", "Test footer - carried over")
            s.run("AddInStorage.SetCompanyList", ["Alpha Co", "Beta Co", "Gamma Co", "Delta Co"])
            s.run("AddInStorage.UpsertLambda", "fxTestCarry", "=LAMBDA(x, x*2)", "carried over by the test")
            want_lambdas = s.run("AddInStorage.LambdaCount")
            out = r("TestHook_Install", good)
            check("the verified download is installed beside the old copy", out.startswith("installed") and os.path.exists(target), out)
            n = lambda proc, *a: s.xl.Run(f"'{new_wb}'!{proc}", *a)
            n("modUpdate.TestHook_Begin", "")
            old_name = s.wb.Name
            took = n("modUpdate.TakeOverFromOlder")
            check("the new copy takes over from the old one", took is True, n("modUpdate.TestHook_Log"))
            check("  setting carried over (DEFAULT_ROW_HEIGHT = 21)", n("AddInStorage.ConstantValue", "DEFAULT_ROW_HEIGHT") == 21)
            check("  text setting carried over", n("AddInStorage.ConstantValue", "myFooter") == "Test footer - carried over")
            companies = n("AddInStorage.CompanyList")
            check("  company list carried over", list(companies or []) == ["Alpha Co", "Beta Co", "Gamma Co", "Delta Co"], companies)
            check("  LAMBDA library carried over", n("AddInStorage.LambdaCount") == want_lambdas
                  and n("AddInStorage.LambdaExists", "fxTestCarry"))
            check("  new setting keeps its default (CHECK_FOR_UPDATES = Yes)",
                  str(n("AddInStorage.ConstantValue", "CHECK_FOR_UPDATES")) == "Yes")
            still_open = True
            try:
                s.xl.Workbooks(old_name)
            except Exception:
                still_open = False
            check("the old copy was unloaded", not still_open)
            # unload the test install again
            # Untick the test install. After the takeover closed this session's first
            # workbook, Excel's COM interface can refuse Application.AddIns; the
            # registry restore below undoes the registration either way.
            try:
                for ai in s.xl.AddIns:
                    if ai.FullName.lower() == target.lower():
                        ai.Installed = False
            except Exception:
                pass
    finally:
        srv.shutdown()
        restore(snap)
        check("registry restored to its state before the test", snapshot() == snap)
        shutil.rmtree(feed, ignore_errors=True)
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]), os.path.abspath(sys.argv[2])))
