r"""
Bundle the Solver LAMBDA library into XL Edge's data (the very-hidden sheet
shtSolverLib), the same way the Monte Carlo library is bundled in shtMonteCarloLib.

    python tools\solver_bundle.py [path to SolverLAMBDAs.txt]

Default source: the built gist file next to this project,
..\..\Solver LAMBDAs\lambda\gist\SolverLAMBDAs.txt.

The sheet holds Function | Formula | Description from row 2 and the library
version in F1. modSolverLib reads it at run time and refuses a bundle whose
version differs from its SOLVER_LIBRARY_VERSION, so the VBA and the LAMBDAs can
never be out of step. The file is parsed with the Solver project's parser, which
mirrors modLambdaLib.ParseGistEntries. Only data\sheets.json is changed.
"""
import io, json, os, re, sys

if not isinstance(sys.stdout, io.TextIOWrapper) or sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
ACCEL = os.path.dirname(os.path.dirname(REPO))
SOLVER = os.path.join(ACCEL, "Solver LAMBDAs", "lambda")
DEFAULT_SRC = os.path.join(SOLVER, "gist", "SolverLAMBDAs.txt")
SHEETS = os.path.join(REPO, "data", "sheets.json")
VBA = os.path.join(REPO, "src", "modules", "modSolverLib.bas")
SHEET_NAME, CODENAME, INDEX = "shtSolverLib", "Sheet3", 3
L = "λ"


def cell(addr, text, fmt="General"):
    return {"address": addr, "formula": text, "value": text, "numberformat": fmt, "bold": False}


def main():
    src_path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_SRC
    sys.path.insert(0, os.path.join(SOLVER, "validate"))
    import sollib                                           # the Solver project's parser
    src = io.open(src_path, encoding="utf-8-sig").read()
    entries = sollib.parse_module(src)
    ver = re.search(r'fx\.SolverVersion' + L + r' = LAMBDA\("([0-9.]+)"\)', src).group(1)
    want = re.search(r'SOLVER_LIBRARY_VERSION As String = "([0-9.]+)"', io.open(VBA, encoding="utf-8").read()).group(1)
    if ver != want:
        sys.exit(f"library is {ver} but modSolverLib.bas expects {want} - change one of them first")

    loose = [cell("$A$1", "Function"), cell("$B$1", "Formula"), cell("$C$1", "Description"),
             cell("$E$1", "Version"), cell("$F$1", ver, "@")]
    for i, (name, formula, doc) in enumerate(entries, start=2):
        f = formula if formula.startswith("=") else "=" + formula
        if len(f) > 32000:
            sys.exit(f"{name}: too long for a cell")
        loose += [cell(f"$A${i}", name), cell(f"$B${i}", f, "@"), cell(f"$C${i}", doc, "@")]
    spec = {"name": SHEET_NAME, "codename": CODENAME, "visible": 2, "index": INDEX,
            "column_widths": {str(c): 8.09 for c in range(1, 8)},
            "used": f"$A$1:$F${len(entries) + 1}", "tables": [], "loose_cells": loose}

    sheets = json.load(io.open(SHEETS, encoding="utf-8"))
    sheets = [s for s in sheets if s["name"] != SHEET_NAME] + [spec]
    sheets.sort(key=lambda s: s["index"])
    if [s["index"] for s in sheets] != list(range(1, len(sheets) + 1)):
        sys.exit("sheet indexes are not 1..n - check data\\sheets.json")
    with io.open(SHEETS, "w", encoding="utf-8", newline="\r\n") as fh:     # the file's own style:
        json.dump(sheets, fh, ensure_ascii=False, indent=1)                  # CRLF, no final newline
    print(f"bundled {len(entries)} functions, library {ver}, into {SHEET_NAME} ({CODENAME})")


if __name__ == "__main__":
    main()
