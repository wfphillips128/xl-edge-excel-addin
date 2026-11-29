r"""
Build XL Edge from source - no hand steps.

    python tools\build.py                 build both editions
    python tools\build.py --edition main  or  --edition company

Reads:   xl-edge\src (code, forms, ribbon)  xl-edge\data (tables, sheets, project)
         ..\company-edition (overlay: extra modules + ribbon groups), for Company only
Writes:  ..\dist\<edition>\<stem>.xlsm, <stem>.xlam, build-report.json

How it works, step by step:
  1. Copy every code file to a temp folder, converting UTF-8 -> Windows-1252
     (the only encoding the VBE imports). A character with no 1252 form stops
     the build instead of silently becoming "?".
  2. In its OWN hidden Excel (macros force-disabled, so no event code runs while
     building), create a blank workbook, build the two sheets and the three
     tables from data\, paste the document-module code (ThisWorkbook, sheets),
     import modules / classes / forms, and compile (Debug > Compile).
  3. Save .xlsm, then save as .xlam. Close Excel (only the process we started).
  4. Write the ribbon (customUI14.xml + 114 icons) into both packages with
     Python's zipfile - the step the Office CustomUI Editor used to do by hand.
  5. Check the result and write build-report.json (sizes, SHA-256, checks).

The files in src\ are never modified. Nothing is installed: the output stays
in dist\ until you choose to install it.
"""
import argparse, hashlib, io, json, os, re, shutil, subprocess, sys, tempfile, threading, time, zipfile
import defusedxml.ElementTree as ET        # hardened XML parser (pip install defusedxml)

if not isinstance(sys.stdout, io.TextIOWrapper) or sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)                                  # ...\xl-edge
PROJECT = os.path.dirname(REPO)                               # ...\Project XL Edge
SRC, DATA = os.path.join(REPO, "src"), os.path.join(REPO, "data")
COMPANY = os.path.join(PROJECT, "company-edition")
DIST = os.environ.get("XLEDGE_DIST") or os.path.join(PROJECT, "dist")   # XLEDGE_DIST: tests only
TEST_VERSION = os.environ.get("XLEDGE_TEST_VERSION")                     # tests only: pretend to be this version
TESTS = os.environ.get("XLEDGE_TESTS") == "1"                            # tests only: keep the '#TEST-HOOKS blocks
MARKER = "<!--EDITION-GROUPS-->"
UI_REL_TYPE = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"

EDITIONS = {
    "main": {"name": "Main", "file_stem": "XL Edge", "updates": "github", "overlay": None},
    "company": {"name": "Company", "file_stem": "XL Edge - Company", "updates": "off", "overlay": COMPANY},
}

FAILS = []


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail else ''}", flush=True)
    if not ok:
        FAILS.append(label)
    return ok


# ------------------------------------------------------------------ source gathering
def edition_config(key):
    cfg = dict(EDITIONS[key])
    if cfg["overlay"]:
        path = os.path.join(cfg["overlay"], "edition.json")
        if not os.path.exists(path):
            sys.exit(f"{key}: overlay not found at {cfg['overlay']}")
        cfg.update(json.load(open(path, encoding="utf-8")))
    return cfg


def code_files(cfg):
    """(kind, path) for every component; overlay modules are added for Company."""
    files = []
    for kind in ("modules", "classes", "forms", "objects"):
        folder = os.path.join(SRC, kind)
        if os.path.isdir(folder):
            files += [(kind, os.path.join(folder, n)) for n in sorted(os.listdir(folder))
                      if n.lower().endswith((".bas", ".cls", ".frm"))]
    if cfg["overlay"]:
        folder = os.path.join(cfg["overlay"], "modules")
        files += [("modules", os.path.join(folder, n)) for n in sorted(os.listdir(folder))
                  if n.lower().endswith((".bas", ".cls"))]
    return files


def strip_test_hooks(text):
    """Remove every block from a line starting '#TEST-HOOKS-BEGIN to one starting
    '#TEST-HOOKS-END (inclusive). Release builds carry no test hooks at all, so
    nothing - not even a worksheet formula - can switch the updater into test mode."""
    out, skipping = [], False
    for ln in text.split("\r\n"):
        if ln.startswith("'#TEST-HOOKS-BEGIN"):
            skipping = True
            continue
        if ln.startswith("'#TEST-HOOKS-END"):
            if not skipping:
                sys.exit("an '#TEST-HOOKS-END without a matching BEGIN")
            skipping = False
            continue
        if not skipping:
            out.append(ln)
    if skipping:
        sys.exit("an '#TEST-HOOKS-BEGIN without a matching END")
    return "\r\n".join(out)


def to_cp1252(src, dest):
    # newline="" keeps the file's own line endings; the VBE needs CRLF (a .frm
    # with bare LF imports its header as code), so normalise to CRLF here.
    text = open(src, encoding="utf-8", newline="").read()
    text = text.replace("\r\n", "\n").replace("\n", "\r\n")
    if not TESTS:
        text = strip_test_hooks(text)
    try:
        data = text.encode("cp1252")
    except UnicodeEncodeError as e:
        line = text.count("\n", 0, e.start) + 1
        sys.exit(f"{os.path.basename(src)} line {line}: character {text[e.start]!r} has no "
                 f"Windows-1252 form and would turn into '?' in the VBE")
    with open(dest, "wb") as f:
        f.write(data)
    frx = os.path.splitext(src)[0] + ".frx"
    if os.path.exists(frx):
        shutil.copy2(frx, os.path.splitext(dest)[0] + ".frx")


def document_body(path):
    """Code of a ThisWorkbook / sheet / form export without its header and Attribute lines."""
    lines = open(path, encoding="utf-8").read().splitlines()
    out, in_header = [], lines[:1] in (["VERSION 1.0 CLASS"], ["VERSION 5.00"])
    for ln in lines:
        if in_header:
            if ln.startswith("Attribute VB_Exposed"):
                in_header = False
            continue
        if re.match(r"^\s*Attribute\s+\w+\.VB_", ln):          # e.g. App.VB_VarHelpID
            continue
        out.append(ln)
    return "\r\n".join(out).strip("\r\n") + "\r\n"


def source_version():
    """XLEDGE_VERSION from src\\modules\\modAbout.bas."""
    text = open(os.path.join(SRC, "modules", "modAbout.bas"), encoding="utf-8").read()
    m = re.search(r'Public Const XLEDGE_VERSION As String = "([^"]+)"', text)
    if not m:
        sys.exit("modAbout.bas: XLEDGE_VERSION not found")
    return m.group(1)


def edition_module(path, cfg, tmp):
    """modEdition.bas with THIS edition's constants. src holds Main's values; an
    overlay edition gets its name, its update switch and its file stem written in."""
    text = open(path, encoding="utf-8", newline="").read()
    updates = "True" if cfg.get("updates") == "github" else "False"
    for const, value in (("XLEDGE_EDITION", f'"{cfg["name"]}"'), ("UPDATES_ENABLED", updates),
                         ("FILE_STEM", f'"{cfg["file_stem"]}"')):
        text, n = re.subn(rf"(Public Const {const} As \w+ = ).*", lambda m: m.group(1) + value, text, count=1)
        if n != 1:
            sys.exit(f"modEdition.bas: constant {const} not found")
    staged_utf8 = os.path.join(tmp, "modEdition.utf8.bas")
    with open(staged_utf8, "w", encoding="utf-8", newline="") as f:
        f.write(text)
    staged = os.path.join(tmp, "modEdition.bas")
    to_cp1252(staged_utf8, staged)
    return staged


def ribbon_xml(cfg):
    xml = open(os.path.join(SRC, "ribbon", "customUI14.xml"), encoding="utf-8").read()
    if MARKER not in xml:
        sys.exit("ribbon: the <!--EDITION-GROUPS--> marker is missing from src\\ribbon\\customUI14.xml")
    extra = ""
    if cfg["overlay"]:
        extra = open(os.path.join(cfg["overlay"], "ribbon-groups.xml"), encoding="utf-8").read().strip()
    return xml.replace(MARKER, extra)


# ------------------------------------------------------------------ Excel helpers
def excel_pids():
    out = subprocess.run(["powershell", "-NoProfile", "-Command",
                          "(Get-Process EXCEL -ErrorAction SilentlyContinue).Id"],
                         capture_output=True, text=True).stdout
    return {int(x) for x in out.split()}


def put_cell(cell, formula, value, numberformat):
    """Write one cell exactly as exported: text stays text (even text starting '=')."""
    if numberformat:
        cell.NumberFormat = numberformat
    if isinstance(value, str) and value == formula:
        if formula.startswith("=") and numberformat != "@":
            cell.Value = "'" + formula
        else:
            cell.Value = value
    elif isinstance(formula, str) and formula.startswith("="):
        cell.Formula = formula
    else:
        cell.Value = value


def table_spec(tname, overlay):
    """A table's data: the edition overlay's copy wins over the shared one."""
    if overlay:
        p = os.path.join(overlay, "data", "tables", tname + ".json")
        if os.path.exists(p):
            return json.load(open(p, encoding="utf-8"))
    return json.load(open(os.path.join(DATA, "tables", tname + ".json"), encoding="utf-8"))


def build_sheets(xl, wb, overlay=None):
    sheets = sorted(json.load(open(os.path.join(DATA, "sheets.json"), encoding="utf-8")), key=lambda s: s["index"])
    while wb.Worksheets.Count < len(sheets):
        wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    for spec in sheets:
        wb.Worksheets(spec["index"]).Name = spec["name"]
    # Code names: Excel hands them out in its own order (a second sheet can get
    # "Sheet1"), so rename every sheet component to a temporary name first, then
    # to its final name - a direct rename can collide with a name already taken.
    by_sheet = {}
    for comp in wb.VBProject.VBComponents:
        if comp.Type == 100 and comp.Name != "ThisWorkbook":
            by_sheet[comp.Properties("Name").Value] = comp
    for i, comp in enumerate(by_sheet.values()):
        comp.Name = f"zzTmpSheet{i}"
    for spec in sheets:
        by_sheet[spec["name"]].Name = spec["codename"]
    for spec in sheets:
        ws = wb.Worksheets(spec["index"])
        for col, width in spec.get("column_widths", {}).items():
            ws.Columns(int(col)).ColumnWidth = width
        for c in spec["loose_cells"]:
            cell = ws.Range(c["address"])
            put_cell(cell, c["formula"], c["value"], c.get("numberformat"))
            if c.get("bold"):
                cell.Font.Bold = True
        for tname in spec["tables"]:
            t = table_spec(tname, overlay)
            rng = ws.Range(t["address"])
            r0, c0, nrows = rng.Row, rng.Column, len(t["values"])
            for j, h in enumerate(t["headers"]):
                ws.Cells(r0, c0 + j).Value = h
            for j, nf in enumerate(t.get("numberformats", [])):
                if nf and nrows:
                    ws.Range(ws.Cells(r0 + 1, c0 + j), ws.Cells(r0 + nrows, c0 + j)).NumberFormat = nf
            for i, row in enumerate(t["values"]):
                for j, v in enumerate(row):
                    f = t["formulas"][i][j] if t.get("formulas") else v
                    nf = t["cell_numberformats"][i][j] if t.get("cell_numberformats") else None
                    put_cell(ws.Cells(r0 + 1 + i, c0 + j), f, v, nf)
            lo = ws.ListObjects.Add(1, rng, None, 1)            # xlSrcRange, xlYes (has headers)
            lo.Name = t["name"]
            if t.get("style"):
                lo.TableStyle = t["style"]
            lo.ShowTotals = t.get("show_totals", False)
            for j, w in enumerate(t.get("column_widths", [])):
                rng.Columns(j + 1).ColumnWidth = w
    for spec in sheets:                                       # visibility last (one must stay visible)
        if spec["visible"] != -1:
            wb.Worksheets(spec["name"]).Visible = spec["visible"]


def build_in_excel(cfg, files, tmp, out_xlsm, out_xlam):
    import pythoncom
    import win32com.client as win32
    pythoncom.CoInitialize()
    before = excel_pids()
    xl = win32.DispatchEx("Excel.Application")
    pids = excel_pids() - before
    done = {"flag": False}

    def watchdog():
        t0 = time.time()
        while time.time() - t0 < 600:
            if done["flag"]:
                return
            time.sleep(1)
        print("   WATCHDOG: build Excel stuck for 10 minutes - closing it", flush=True)
        for pid in pids:
            subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True)
    threading.Thread(target=watchdog, daemon=True).start()

    result = {}
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AutomationSecurity = 3                              # no macros run while building
        xl.EnableEvents = False
        wb = xl.Workbooks.Add()
        vbp = wb.VBProject
        project = json.load(open(os.path.join(DATA, "project.json"), encoding="utf-8"))
        vbp.Name = project["project_name"]
        have = {r.GUID.upper() for r in vbp.References}
        for ref in project["references"]:
            if ref["guid"].upper() not in have:
                vbp.References.AddFromGuid(ref["guid"], ref["major"], ref["minor"])

        build_sheets(xl, wb, cfg["overlay"])

        for kind, path in files:
            if kind == "objects":
                name = os.path.splitext(os.path.basename(path))[0]
                cm = vbp.VBComponents(name).CodeModule
                if cm.CountOfLines:
                    cm.DeleteLines(1, cm.CountOfLines)
                cm.AddFromString(document_body(path))
            elif kind == "forms" and not os.path.exists(os.path.splitext(path)[0] + ".frx"):
                # A form with no designer file (.frx): its controls are created in code
                # when it opens, so create a blank UserForm and paste the code. (The VBE
                # refuses to import a .frm without its .frx.)
                name = os.path.splitext(os.path.basename(path))[0]
                comp = vbp.VBComponents.Add(3)                  # vbext_ct_MSForm
                comp.Name = name
                m = re.search(r'^\s*Caption\s*=\s*"([^"]*)"', open(path, encoding="utf-8").read(), re.M)
                if m:
                    comp.Properties("Caption").Value = m.group(1)
                staged = os.path.join(tmp, name + ".code.bas")
                with open(staged, "w", encoding="utf-8", newline="") as fh:
                    fh.write(document_body(path))
                to_cp1252(staged, staged + ".1252")             # same 1252 check as every other file
                cm = comp.CodeModule
                if cm.CountOfLines:
                    cm.DeleteLines(1, cm.CountOfLines)
                cm.AddFromString(open(staged + ".1252", "rb").read().decode("cp1252"))
            else:
                staged = os.path.join(tmp, os.path.basename(path))
                if kind == "modules" and os.path.basename(path).lower() == "modedition.bas":
                    staged = edition_module(path, cfg, tmp)
                elif TEST_VERSION and os.path.basename(path).lower() == "modabout.bas":
                    text = open(path, encoding="utf-8", newline="").read()
                    text = re.sub(r'(Public Const XLEDGE_VERSION As String = )"[^"]*"',
                                  lambda m: m.group(1) + f'"{TEST_VERSION}"', text, count=1)
                    with open(staged + ".utf8", "w", encoding="utf-8", newline="") as fh:
                        fh.write(text)
                    to_cp1252(staged + ".utf8", staged)
                else:
                    to_cp1252(path, staged)
                comp = vbp.VBComponents.Import(staged)
                if kind == "forms":
                    # The VBE inserts a blank line at the top of a form's code on every
                    # import; remove it so repeated builds do not drift.
                    cm = comp.CodeModule
                    while cm.CountOfLines and not cm.Lines(1, 1).strip():
                        cm.DeleteLines(1, 1)

        props = wb.BuiltinDocumentProperties
        # Excel's add-in list matches entries by TITLE: two files both titled
        # "XL Edge" are treated as one add-in, so AddIns.Add hands back the old
        # entry instead of adding the new file. A versioned title keeps each
        # build distinct (and tells the user which version is ticked).
        ver = TEST_VERSION or source_version()
        props("Title").Value = (f"XL Edge {ver}" if cfg["name"] == "Main" else f"XL Edge ({cfg['name']}) {ver}")
        props("Author").Value = "W Phillips"
        props("Company").Value = "edgewisedata.com"
        props("Comments").Value = f"XL Edge {cfg['name']} edition. Built by tools\\build.py."

        xl.VBE.ActiveVBProject = vbp
        ctl = xl.VBE.CommandBars.FindControl(Type=1, Id=578)   # Debug > Compile
        ctl.Execute()
        result["compiled"] = not xl.VBE.CommandBars.FindControl(Type=1, Id=578).Enabled
        result["components"] = sorted(c.Name for c in vbp.VBComponents)
        result["public_procs"] = sorted({m.group(1).lower()
                                         for c in vbp.VBComponents if c.CodeModule.CountOfLines
                                         for m in re.finditer(r"^(?:Public\s+)?Sub\s+(\w+)",
                                                              c.CodeModule.Lines(1, c.CodeModule.CountOfLines),
                                                              re.M | re.I)})
        result["names"] = [n.Name for n in wb.Names]
        result["hooks"] = sorted({c.Name for c in vbp.VBComponents if c.CodeModule.CountOfLines
                                  and "TestHook_" in c.CodeModule.Lines(1, c.CodeModule.CountOfLines)})
        wb.SaveAs(out_xlsm, FileFormat=52)                      # xlOpenXMLWorkbookMacroEnabled
        wb.IsAddin = True
        wb.SaveAs(out_xlam, FileFormat=55)                      # xlOpenXMLAddIn
        wb.Close(False)
    finally:
        done["flag"] = True
        try:
            xl.Quit()
        except Exception:
            pass
        time.sleep(1)
        for pid in pids:
            subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True)
        pythoncom.CoUninitialize()
    return result


# ------------------------------------------------------------------ ribbon injection
def inject_ribbon(package, xml_text):
    """Rewrite the OOXML package with the ribbon and its icons added."""
    ui_dir = os.path.join(SRC, "ribbon")
    tmp = package + ".tmp"
    with zipfile.ZipFile(package) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "_rels/.rels":
                s = data.decode("utf-8")
                if UI_REL_TYPE not in s:
                    s = s.replace("</Relationships>",
                                  f'<Relationship Id="xleRibbon" Type="{UI_REL_TYPE}" '
                                  f'Target="customUI/customUI14.xml"/></Relationships>')
                data = s.encode("utf-8")
            elif item.filename == "[Content_Types].xml":
                s = data.decode("utf-8")
                if 'Extension="png"' not in s:
                    s = s.replace("<Default ", '<Default Extension="png" ContentType="image/png"/><Default ', 1)
                data = s.encode("utf-8")
            elif item.filename.startswith("customUI/"):
                continue
            zout.writestr(item, data)
        zout.writestr("customUI/customUI14.xml", xml_text.encode("utf-8"))
        zout.write(os.path.join(ui_dir, "_rels", "customUI14.xml.rels"), "customUI/_rels/customUI14.xml.rels")
        img = os.path.join(ui_dir, "images")
        for n in sorted(os.listdir(img)):
            zout.write(os.path.join(img, n), "customUI/images/" + n)
    os.replace(tmp, package)


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 16), b""):
            h.update(block)
    return h.hexdigest()


# ------------------------------------------------------------------ main
def build(key):
    cfg = edition_config(key)
    print(f"\n=== Building {cfg['name']} edition ===", flush=True)
    files = code_files(cfg)
    xml_text = ribbon_xml(cfg)
    ET.fromstring(xml_text.encode("utf-8"))                    # malformed XML stops here
    ids = re.findall(r'\bid="([^"]+)"', xml_text)
    dupes = sorted({i for i in ids if ids.count(i) > 1})
    if dupes:                                                  # a duplicate id hides the whole tab, silently
        sys.exit(f"ribbon: duplicate id(s) {dupes}")

    out_dir = os.path.join(DIST, key)
    os.makedirs(out_dir, exist_ok=True)
    out_xlsm = os.path.join(out_dir, cfg["file_stem"] + ".xlsm")
    out_xlam = os.path.join(out_dir, cfg["file_stem"] + ".xlam")
    for p in (out_xlsm, out_xlam):
        if os.path.exists(p):
            os.remove(p)

    tmp = tempfile.mkdtemp(prefix="xle-build-")
    try:
        t0 = time.time()
        res = build_in_excel(cfg, files, tmp, out_xlsm, out_xlam)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    for p in (out_xlsm, out_xlam):
        inject_ribbon(p, xml_text)

    # ---- checks
    expected = sorted({os.path.splitext(os.path.basename(p))[0] for _, p in files})
    check("project compiles (Debug > Compile)", res["compiled"])
    check("component list is exactly the edition's", res["components"] == expected,
          "" if res["components"] == expected else
          f"missing {sorted(set(expected) - set(res['components']))}, extra {sorted(set(res['components']) - set(expected))}")
    ui = ET.fromstring(xml_text.encode("utf-8"))
    actions = sorted({el.get("onAction") for el in ui.iter() if el.get("onAction")})
    missing = [a for a in actions if a.lower() not in res["public_procs"]]
    check(f"all {len(actions)} ribbon onAction macros exist", not missing, missing[:10])
    groups = [g.get("id") for g in ui.iter() if g.tag.endswith("}group")]
    # Edition separation, checked generically from the private overlay (so this
    # public file names nothing private): Main must contain none of the
    # overlay's modules or ribbon groups; an overlay edition must contain all.
    overlay_cfg = edition_config("company") if os.path.isdir(COMPANY) else None
    if overlay_cfg:
        o_mods = {os.path.splitext(m)[0] for m in overlay_cfg.get("extra_modules", [])}
        frag = ET.fromstring(("<r xmlns='http://schemas.microsoft.com/office/2009/07/customui'>"
                              + open(os.path.join(COMPANY, "ribbon-groups.xml"), encoding="utf-8").read()
                              + "</r>").encode("utf-8"))
        o_groups = {g.get("id") for g in frag.iter() if g.tag.endswith("}group")}
        has_mods, has_groups = o_mods & set(res["components"]), o_groups & set(groups)
        if cfg["overlay"]:
            check("edition's own modules and ribbon groups present",
                  has_mods == o_mods and has_groups == o_groups)
        else:
            check("no private-edition modules or ribbon groups in this build", not has_mods and not has_groups)
    check("no stray workbook names", not res["names"], res["names"][:5])
    if TESTS:
        print("  [NOTE] TEST BUILD: test hooks kept (XLEDGE_TESTS=1) - never release this file")
    else:
        check("no test hooks in a release build", not res["hooks"], res["hooks"])
    with zipfile.ZipFile(out_xlam) as z:
        imgs = [n for n in z.namelist() if n.startswith("customUI/images/")]
    check("ribbon icons embedded", len(imgs) == len(os.listdir(os.path.join(SRC, "ribbon", "images"))), len(imgs))

    report = {"edition": cfg["name"], "built": time.strftime("%Y-%m-%d %H:%M:%S"),
              "seconds": round(time.time() - t0, 1), "components": res["components"],
              "ribbon_groups": groups, "files": {}}
    for p in (out_xlsm, out_xlam):
        report["files"][os.path.basename(p)] = {"size": os.path.getsize(p), "sha256": sha256(p)}
    json.dump(report, open(os.path.join(out_dir, "build-report.json"), "w", encoding="utf-8"), indent=1)
    print(f"  -> {out_xlam}  ({report['seconds']}s)")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--edition", choices=["main", "company", "all"], default="all")
    a = ap.parse_args()
    for key in (["main", "company"] if a.edition == "all" else [a.edition]):
        build(key)
    print(f"\n{'=' * 60}\n{'BUILD OK' if not FAILS else 'BUILD FAILED: ' + '; '.join(FAILS)}")
    sys.exit(1 if FAILS else 0)


if __name__ == "__main__":
    main()
