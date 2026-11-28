r"""
Release gate 6: the built add-in must carry the shipping data, nothing else.

    python tools\data_check.py <built .xlam> main|company

Exports the built add-in (a copy, macros disabled) and compares every table with
the shipping defaults in data\tables (Company: the overlay's tables win). A table
that differs means the build picked up someone's own settings - for example a
re-export from an installed copy - and the release is refused.
"""
import json, os, subprocess, sys, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
COMPANY = os.path.join(os.path.dirname(REPO), "company-edition")
KEYS = ("address", "headers", "values", "cell_numberformats")


def main(xlam, edition):
    out = tempfile.mkdtemp(prefix="xle-datacheck-")
    subprocess.run([sys.executable, os.path.join(HERE, "export_workbook.py"), xlam, out], check=True,
                   capture_output=True)
    bad = []
    for name in sorted(os.listdir(os.path.join(out, "tables"))):
        built = json.load(open(os.path.join(out, "tables", name), encoding="utf-8"))
        src = os.path.join(REPO, "data", "tables", name)
        if edition == "company" and os.path.exists(os.path.join(COMPANY, "data", "tables", name)):
            src = os.path.join(COMPANY, "data", "tables", name)
        if not os.path.exists(src):
            bad.append(f"{name}: in the add-in but has no shipping default")
            continue
        want = json.load(open(src, encoding="utf-8"))
        diff = [k for k in KEYS if built.get(k) != want.get(k)]
        print(f"  [{'same' if not diff else 'DIFF'}] {name[:-5]}" + (f"  ({', '.join(diff)})" if diff else ""))
        if diff:
            bad.append(name)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]), sys.argv[2]))
