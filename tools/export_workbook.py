r"""
Export an XL Edge workbook (.xlsm/.xlam) into plain source files.

    python export_workbook.py "<workbook>" "<out folder>"

Writes, under <out folder>:
  modules\*.bas  classes\*.cls  forms\*.frm + *.frx   (VBComponents.Export, Windows-1252)
  objects\<Name>.cls      ThisWorkbook / sheet code (document modules)
  tables\<table>.json     every ListObject: sheet, address, headers, values, formulas
  sheets.json             sheet names, visibility, code names, loose cells outside tables
  ribbon\customUI14.xml + ribbon\images\*  (copied straight out of the ZIP)
  manifest.json           workbook properties and a list of everything exported

Safety: works on a COPY in a temp folder, in its own hidden Excel, with macros
force-disabled (AutomationSecurity = 3), so Workbook_Open never runs. Only the
Excel process this script started is closed. The original file is only read.
"""
import io, json, os, shutil, subprocess, sys, tempfile, time, zipfile

import pythoncom
import win32com.client as win32

KIND = {1: "modules", 2: "classes", 3: "forms", 100: "objects"}
EXT = {1: ".bas", 2: ".cls", 3: ".frm", 100: ".cls"}


def excel_pids():
    out = subprocess.run(["powershell", "-NoProfile", "-Command",
                          "(Get-Process EXCEL -ErrorAction SilentlyContinue).Id"],
                         capture_output=True, text=True).stdout
    return {int(x) for x in out.split()}


def jsonable(v):
    if v is None or isinstance(v, (str, int, float, bool)):
        return v
    return str(v)


def grid(v):
    """Range.Value comes back as a scalar for one cell, tuples of tuples otherwise."""
    if not isinstance(v, tuple):
        return [[jsonable(v)]]
    return [[jsonable(c) for c in row] for row in v]


def main(src, out):
    src, out = os.path.abspath(src), os.path.abspath(out)
    if os.path.exists(out):
        shutil.rmtree(out)
    os.makedirs(out)
    tmp = tempfile.mkdtemp(prefix="xle-export-")
    copy = os.path.join(tmp, "export-" + os.path.basename(src))
    shutil.copy2(src, copy)

    # 1) Ribbon and images straight from the ZIP (no Excel needed)
    with zipfile.ZipFile(copy) as z:
        for n in z.namelist():
            if n.startswith("customUI/"):
                dest = os.path.join(out, "ribbon", n[len("customUI/"):].replace("/", os.sep))
                os.makedirs(os.path.dirname(dest), exist_ok=True)
                with open(dest, "wb") as f:
                    f.write(z.read(n))

    # 2) VBA and sheets through Excel
    pythoncom.CoInitialize()
    before = excel_pids()
    xl = win32.DispatchEx("Excel.Application")
    pids = excel_pids() - before
    manifest = {"source": src, "exported": time.strftime("%Y-%m-%d %H:%M:%S"), "components": [], "tables": []}
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AutomationSecurity = 3          # msoAutomationSecurityForceDisable
        xl.EnableEvents = False
        wb = xl.Workbooks.Open(copy, UpdateLinks=0, ReadOnly=True)
        manifest["IsAddin"] = bool(wb.IsAddin)
        for prop in ("Title", "Subject", "Author", "Comments", "Company"):
            try:
                manifest[prop] = jsonable(wb.BuiltinDocumentProperties(prop).Value)
            except Exception:
                pass

        vbp = wb.VBProject
        manifest["project_name"] = vbp.Name
        manifest["project_description"] = vbp.Description
        manifest["references"] = [{"name": r.Name, "guid": r.GUID, "major": r.Major, "minor": r.Minor,
                                   "builtin": bool(r.BuiltIn), "path": r.FullPath} for r in vbp.References]
        manifest["names"] = [{"name": n.Name, "refers_to": n.RefersTo, "visible": bool(n.Visible)}
                             for n in wb.Names]
        for comp in vbp.VBComponents:
            t = comp.Type
            folder = os.path.join(out, KIND.get(t, "other"))
            os.makedirs(folder, exist_ok=True)
            path = os.path.join(folder, comp.Name + EXT.get(t, ".txt"))
            comp.Export(path)
            lines = comp.CodeModule.CountOfLines
            manifest["components"].append({"name": comp.Name, "type": t, "lines": lines,
                                           "file": os.path.relpath(path, out)})

        sheets = []
        os.makedirs(os.path.join(out, "tables"), exist_ok=True)
        for ws in wb.Worksheets:
            info = {"name": ws.Name, "codename": ws.CodeName, "visible": ws.Visible, "index": ws.Index,
                    "column_widths": {str(c): ws.Columns(c).ColumnWidth for c in range(1, 8)},
                    "used": ws.UsedRange.Address, "tables": [], "loose_cells": []}
            covered = []
            for lo in ws.ListObjects:
                rng = lo.Range
                t = {"name": lo.Name, "sheet": ws.Name, "address": rng.Address,
                     "show_totals": bool(lo.ShowTotals), "style": jsonable(lo.TableStyle.Name if lo.TableStyle else None),
                     "headers": grid(lo.HeaderRowRange.Value)[0],
                     "values": grid(lo.DataBodyRange.Value2) if lo.DataBodyRange is not None else [],
                     "numberformats": [jsonable(c.NumberFormat) for c in lo.DataBodyRange.Columns] if lo.DataBodyRange is not None else [],
                     "column_widths": [c.ColumnWidth for c in rng.Columns],
                     "cell_numberformats": [[jsonable(lo.DataBodyRange.Cells(i, j).NumberFormat)
                                             for j in range(1, lo.DataBodyRange.Columns.Count + 1)]
                                            for i in range(1, lo.DataBodyRange.Rows.Count + 1)]
                                           if lo.DataBodyRange is not None else [],
                     "formulas": grid(lo.DataBodyRange.Formula) if lo.DataBodyRange is not None else []}
                with io.open(os.path.join(out, "tables", lo.Name + ".json"), "w", encoding="utf-8") as f:
                    json.dump(t, f, indent=1, ensure_ascii=False)
                info["tables"].append(lo.Name)
                manifest["tables"].append(lo.Name)
                covered.append(rng)
            # cells that hold something but are not inside a table (labels, bundle cells, ...)
            used = ws.UsedRange
            vals, forms = grid(used.Value2), grid(used.Formula)
            r0, c0 = used.Row, used.Column
            for i, row in enumerate(forms):
                for j, fx in enumerate(row):
                    if fx in (None, ""):
                        continue
                    cell = ws.Cells(r0 + i, c0 + j)
                    if any(xl.Intersect(cell, rg) is not None for rg in covered):
                        continue
                    info["loose_cells"].append({"address": cell.Address, "formula": fx,
                                                "value": vals[i][j], "numberformat": jsonable(cell.NumberFormat),
                                                "bold": bool(cell.Font.Bold)})
            sheets.append(info)
        with io.open(os.path.join(out, "sheets.json"), "w", encoding="utf-8") as f:
            json.dump(sheets, f, indent=1, ensure_ascii=False)
        wb.Close(False)
    finally:
        try:
            xl.Quit()
        except Exception:
            pass
        time.sleep(1)
        for pid in pids:
            subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True)
        pythoncom.CoUninitialize()
        shutil.rmtree(tmp, ignore_errors=True)

    with io.open(os.path.join(out, "manifest.json"), "w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=1, ensure_ascii=False)
    print(f"exported {len(manifest['components'])} components, {len(manifest['tables'])} tables -> {out}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
