r"""
Compare two XL Edge builds part by part (the parity gate, and later a
"what changed since the last release" check).

    python tools\parity.py <reference workbook> <candidate workbook>

Both files are exported with export_workbook.py (copies, macros disabled) and
compared:
  - VBA code of every component (ignoring identifier CASE, which the VBE
    re-cases project-wide on its own, and trailing blank lines)
  - project references, sheet names / code names / visibility
  - every table: address, headers, every cell value, number formats
  - every loose cell (labels, the Monte Carlo bundle)
  - the ribbon, compared as XML elements (so whitespace and comments do not count)
  - the icon files, byte for byte
Exit code 0 only when nothing differs, apart from differences listed as
intended at the end of the report.
"""
import hashlib, io, json, os, re, subprocess, sys, tempfile
import defusedxml.ElementTree as ET        # hardened XML parser (pip install defusedxml)

if not isinstance(sys.stdout, io.TextIOWrapper) or sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
DIFFS, INTENDED = [], []


def export(path, out):
    subprocess.run([sys.executable, os.path.join(HERE, "export_workbook.py"), path, out], check=True,
                   capture_output=True)


def code(path):
    text = open(path, "rb").read().decode("cp1252").replace("\r\n", "\n")
    if path.lower().endswith(".frm"):                    # designer header: compare code part only
        text = text[text.find("Attribute VB_Name"):]
    lines = [ln.rstrip() for ln in text.split("\n")]
    while lines and not lines[-1]:
        lines.pop()
    return [ln.lower() for ln in lines], lines


def diff(label, detail=""):
    DIFFS.append(label)
    print(f"  [DIFF] {label}{('  ' + detail) if detail else ''}")


def same(label, detail=""):
    print(f"  [same] {label}")


def element_signature(el):
    """Ribbon element as comparable text, ignoring whitespace and comments."""
    attrs = " ".join(f'{k}="{v}"' for k, v in sorted(el.attrib.items()))
    return [f"<{el.tag.split('}')[-1]} {attrs}>"] + [s for c in el for s in element_signature(c)]


def main(ref, cand):
    tmp = tempfile.mkdtemp(prefix="xle-parity-")
    a, b = os.path.join(tmp, "ref"), os.path.join(tmp, "cand")
    print(f"reference: {ref}\ncandidate: {cand}\n")
    export(ref, a)
    export(cand, b)
    ma, mb = (json.load(open(os.path.join(x, "manifest.json"), encoding="utf-8")) for x in (a, b))

    # --- components
    ca = {c["name"]: c["file"] for c in ma["components"]}
    cb = {c["name"]: c["file"] for c in mb["components"]}
    if set(ca) != set(cb):
        diff("component list", f"only in reference {sorted(set(ca) - set(cb))}, only in candidate {sorted(set(cb) - set(ca))}")
    n_same = 0
    for name in sorted(set(ca) & set(cb)):
        la, ra = code(os.path.join(a, ca[name]))
        lb, rb = code(os.path.join(b, cb[name]))
        if la == lb:
            n_same += 1
            if ra != rb:
                INTENDED.append(f"{name}: identifier casing only (VBE re-cases names project-wide)")
        else:
            first = next((i for i, (x, y) in enumerate(zip(la, lb)) if x != y), min(len(la), len(lb)))
            diff(f"code of {name}", f"first difference at line {first + 1}: "
                                    f"{(ra[first] if first < len(ra) else '<end>')!r} vs {(rb[first] if first < len(rb) else '<end>')!r}")
    same(f"code identical in {n_same} of {len(set(ca) & set(cb))} components")

    # --- references
    ra_ = [(r["guid"], r["major"], r["minor"]) for r in ma["references"]]
    rb_ = [(r["guid"], r["major"], r["minor"]) for r in mb["references"]]
    (same if ra_ == rb_ else diff)("project references")

    # --- workbook names
    junk = [n["name"] for n in ma["names"] if re.match(r"^_xl(pm|op)\.", n["name"])]
    real_a = sorted(n["name"] for n in ma["names"] if n["name"] not in junk)
    real_b = sorted(n["name"] for n in mb["names"])
    (same if real_a == real_b else diff)("workbook names", f"{real_a} vs {real_b}" if real_a != real_b else "")
    if junk:
        INTENDED.append(f"{len(junk)} hidden _xlpm./_xlop. names (LAMBDA-parsing debris) not carried over")

    # --- sheets, tables, loose cells
    sa = {s["name"]: s for s in json.load(open(os.path.join(a, "sheets.json"), encoding="utf-8"))}
    sb = {s["name"]: s for s in json.load(open(os.path.join(b, "sheets.json"), encoding="utf-8"))}
    if set(sa) != set(sb):
        diff("sheet names", f"{sorted(sa)} vs {sorted(sb)}")
    for name in sorted(set(sa) & set(sb)):
        x, y = sa[name], sb[name]
        for key in ("codename", "index", "tables"):
            if x[key] != y[key]:
                diff(f"{name}.{key}", f"{x[key]} vs {y[key]}")
        vis_a, vis_b = x["visible"], y["visible"]
        if vis_a != vis_b:
            diff(f"{name}.visible", f"{vis_a} vs {vis_b}")
        cells_a = {c["address"]: (c["formula"], c["value"], c.get("numberformat")) for c in x["loose_cells"]}
        cells_b = {c["address"]: (c["formula"], c["value"], c.get("numberformat")) for c in y["loose_cells"]}
        bad = [ad for ad in sorted(set(cells_a) | set(cells_b)) if cells_a.get(ad) != cells_b.get(ad)]
        if bad:
            diff(f"{name}: {len(bad)} loose cells differ", f"first {bad[0]}: {cells_a.get(bad[0])!r:.120} vs {cells_b.get(bad[0])!r:.120}")
        else:
            same(f"{name}: all {len(cells_a)} loose cells")
    for t in sorted(set(ma["tables"]) | set(mb["tables"])):
        pa, pb = os.path.join(a, "tables", t + ".json"), os.path.join(b, "tables", t + ".json")
        if not (os.path.exists(pa) and os.path.exists(pb)):
            diff(f"table {t} missing on one side")
            continue
        ta, tb = json.load(open(pa, encoding="utf-8")), json.load(open(pb, encoding="utf-8"))
        bad = [k for k in ("address", "headers", "values", "formulas", "cell_numberformats", "style", "show_totals")
               if ta.get(k) != tb.get(k)]
        if bad:
            diff(f"table {t}", ", ".join(f"{k}: {ta.get(k)!r:.80} vs {tb.get(k)!r:.80}" for k in bad))
        else:
            same(f"table {t}: {len(ta['values'])} rows x {len(ta['headers'])} columns")

    # --- ribbon
    xa = ET.parse(os.path.join(a, "ribbon", "customUI14.xml")).getroot()
    xb = ET.parse(os.path.join(b, "ribbon", "customUI14.xml")).getroot()
    ea, eb = element_signature(xa), element_signature(xb)
    if ea == eb:
        same(f"ribbon: {len(ea)} elements")
    else:
        first = next((i for i, (p, q) in enumerate(zip(ea, eb)) if p != q), min(len(ea), len(eb)))
        diff("ribbon", f"{len(ea)} vs {len(eb)} elements; first difference: "
                       f"{(ea[first] if first < len(ea) else '<end>')[:110]} vs {(eb[first] if first < len(eb) else '<end>')[:110]}")
    ia, ib = os.path.join(a, "ribbon", "images"), os.path.join(b, "ribbon", "images")
    ha = {n: hashlib.sha256(open(os.path.join(ia, n), "rb").read()).hexdigest() for n in os.listdir(ia)}
    hb = {n: hashlib.sha256(open(os.path.join(ib, n), "rb").read()).hexdigest() for n in os.listdir(ib)}
    (same if ha == hb else diff)(f"ribbon icons: {len(ha)} files byte for byte")

    print(f"\n{'=' * 64}")
    for i in sorted(set(INTENDED)):
        print("  intended:", i)
    print(f"{'PARITY OK' if not DIFFS else 'PARITY FAILED: ' + str(len(DIFFS)) + ' difference(s)'}")
    return 1 if DIFFS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]), os.path.abspath(sys.argv[2])))
