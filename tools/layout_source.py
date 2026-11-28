r"""
Turn an export (from export_workbook.py) into the source tree the build reads.

    python layout_source.py <export dir> main      -> xl-edge\src, xl-edge\data
    python layout_source.py <export dir> company   -> ..\company-edition (overlay only)

Main writes everything shared. Company writes ONLY what differs from Main:
modules that Main does not have, and the ribbon groups that Main keeps
commented out (they become ribbon-groups.xml, inserted at the
<!--EDITION-GROUPS--> marker). Code is converted Windows-1252 -> UTF-8 so
the files can be edited safely; build.py converts back on import.
"""
import io, json, os, re, shutil, sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)                       # ...\xl-edge
COMPANY = os.path.join(os.path.dirname(REPO), "company-edition")
MARKER = "<!--EDITION-GROUPS-->"
# Ribbon groups that Main keeps commented out are the private edition's groups.
BLOCK = re.compile(r"<!--\s*\r?\n(\s*<group id=\"[^\"]+\".*?</group>)\s*\r?\n-->", re.S)


def to_utf8(src, dest):
    data = open(src, "rb").read().decode("cp1252")
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    with open(dest, "w", encoding="utf-8", newline="") as f:
        f.write(data)


def main(export, edition):
    if edition == "main":
        src, data = os.path.join(REPO, "src"), os.path.join(REPO, "data")
        for d in (src, data):
            if os.path.exists(d):
                shutil.rmtree(d)
        for kind in ("modules", "classes", "forms", "objects"):
            folder = os.path.join(export, kind)
            if not os.path.isdir(folder):
                continue
            for name in os.listdir(folder):
                s, t = os.path.join(folder, name), os.path.join(src, kind, name)
                if name.lower().endswith(".frx"):
                    os.makedirs(os.path.dirname(t), exist_ok=True)
                    shutil.copy2(s, t)
                else:
                    to_utf8(s, t)
        shutil.copytree(os.path.join(export, "ribbon"), os.path.join(src, "ribbon"))
        ui = os.path.join(src, "ribbon", "customUI14.xml")
        xml = open(ui, encoding="utf-8").read()
        m = BLOCK.search(xml)
        if not m:
            sys.exit("Main ribbon: no commented-out ribbon group found")
        with open(ui, "w", encoding="utf-8", newline="") as f:
            f.write(xml[:m.start()] + MARKER + xml[m.end():])
        shutil.copytree(os.path.join(export, "tables"), os.path.join(data, "tables"))
        shutil.copy2(os.path.join(export, "sheets.json"), os.path.join(data, "sheets.json"))
        man = json.load(open(os.path.join(export, "manifest.json"), encoding="utf-8"))
        project = {"project_name": man["project_name"],
                   "references": [r for r in man["references"] if not r["builtin"]],
                   "components": sorted(c["name"] for c in man["components"])}
        json.dump(project, open(os.path.join(data, "project.json"), "w", encoding="utf-8"), indent=1)
        print("main source ->", REPO)
    else:
        main_mods = {os.path.splitext(n)[0].lower()
                     for k in ("modules", "classes", "forms") if os.path.isdir(os.path.join(REPO, "src", k))
                     for n in os.listdir(os.path.join(REPO, "src", k))}
        os.makedirs(os.path.join(COMPANY, "modules"), exist_ok=True)
        extra = []
        for name in os.listdir(os.path.join(export, "modules")):
            if os.path.splitext(name)[0].lower() not in main_mods:
                to_utf8(os.path.join(export, "modules", name), os.path.join(COMPANY, "modules", name))
                extra.append(name)
        xml = open(os.path.join(export, "ribbon", "customUI14.xml"), encoding="utf-8").read()
        main_ui = open(os.path.join(REPO, "src", "ribbon", "customUI14.xml"), encoding="utf-8").read()
        main_ids = set(re.findall(r'<group id="([^"]+)"', main_ui))
        m = next((g for g in re.finditer(r"(\s*<group id=\"([^\"]+)\".*?</group>)", xml, re.S)
                  if g.group(2) not in main_ids), None)
        if not m:
            sys.exit("private edition ribbon: no group beyond Main's was found")
        with open(os.path.join(COMPANY, "ribbon-groups.xml"), "w", encoding="utf-8", newline="") as f:
            f.write(m.group(1).strip("\r\n") + "\r\n")
        cfg = os.path.join(COMPANY, "edition.json")
        if not os.path.exists(cfg):
            json.dump({"name": "Company", "file_stem": "XL Edge - Company", "updates": "off",
                       "extra_modules": sorted(extra)}, open(cfg, "w", encoding="utf-8"), indent=1)
        print("company overlay ->", COMPANY, "extra modules:", extra)


if __name__ == "__main__":
    main(os.path.abspath(sys.argv[1]), sys.argv[2])
