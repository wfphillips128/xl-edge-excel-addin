r"""
LAMBDA Solver: the bundled Solver LAMBDA library, Solver models read from the
sheet's hidden solver_* names (written here the way Excel's Solver writes them),
Simplex LP solves with Keep and Restore, the save round trip, and the cell-model
compiler (Smooth Nonlinear, Evolutionary, Nelder-Mead, live formulas, refusals).

    python tools\tests\test_solver.py [TEST build .xlam, default dist-test\main\XL Edge.xlam]

Needs a TEST build (XLEDGE_TESTS=1) for the one hook it uses, TestHook_ResaveModel.
Known answers:
  Wyndor        max 3x + 5y, x <= 4, 2y <= 12, 3x + 2y <= 18     -> 36 at (2, 6)
  Diet          min 2x + 3y, x + y >= 4, x + 3y >= 6               -> 9 at (3, 1)
  Integer       max 5a + 4b + 3c, 2a+3b+c <= 5, 4a+b+2c <= 11,
                3a+4b+2c <= 8, all integer                          -> 13 at (2, 0, 1)
  Knapsack      max 10a + 13b + 7c, 3a + 4b + 2c <= 6, binary       -> 20 at (0, 1, 1)
  Lower bound   min x, x >= -5, non-negative ticked                 -> -5 (an explicit lower
                bound overrides "make unconstrained variables non-negative", as in Solver)
"""
import os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from vbatest import VbaSession                    # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
FAILS = []
TOL = 1e-6


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


def near(a, b, tol=TOL):
    try:
        return abs(float(a) - float(b)) <= tol * (1 + abs(float(b)))
    except (TypeError, ValueError):
        return False


def solver_model(ws, opt, typ, adj, cons, neg=1, eng=2, val=0):
    """The hidden names Excel's Solver saves. cons: (lhs, rel code, rhs RefersTo)."""
    sh = ws.Name
    q = lambda a: "=" + ",".join(f"'{sh}'!{p}" for p in a.split(","))
    names = {"solver_typ": f"={typ}", "solver_val": f"={val}", "solver_adj": q(adj),
             "solver_num": f"={len(cons)}", "solver_neg": f"={neg}", "solver_eng": f"={eng}",
             "solver_tol": "=0.05", "solver_nod": "=1000", "solver_tim": "=100", "solver_ver": "=3"}
    if opt:
        names["solver_opt"] = q(opt)
    for i, (lhs, rel, rhs) in enumerate(cons, start=1):
        names[f"solver_lhs{i}"] = q(lhs)
        names[f"solver_rel{i}"] = f"={rel}"
        names[f"solver_rhs{i}"] = rhs if rhs.startswith("=") else q(rhs)
    for k, v in names.items():
        ws.Names.Add(Name=k, RefersTo=v, Visible=False)


def sheet(wb, name):
    ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = name
    return ws


def solve(s, ws, keep=True):
    r = s.run("modSolverEngine.SolveSheetModel", ws, keep)
    return r if isinstance(r, str) else list(r)


def name_text(ws, key):
    for nm in ws.Names:
        if nm.Name.split("!")[-1].lower() == key:
            return nm.RefersTo
    return None


def fx_names(wb):
    return [n.Name for n in wb.Names if n.Name.split("!")[-1].lower().startswith(("fx.", "xle_solver_eval"))]


def summary(ws, addr, n):
    """A spilled Info = TRUE summary at addr, as {label: value}."""
    rng = ws.Range(addr)
    if not rng.HasSpill:
        return {"formula result": rng.Value2}
    return {r[0]: r[1] for r in rng.SpillingToRange.Value2}


def phase7(s, wb):
    """Smooth Nonlinear, Evolutionary and Nelder-Mead on cell models (the compiler)."""
    xl = s.xl
    # ---- min (x - p1)^2 + (y - p2)^2, x + y <= 2; p1 on this sheet, p2 on another sheet
    prm = sheet(wb, "Params")
    prm.Range("A1").Value = 2
    ws = sheet(wb, "Smooth")
    ws.Range("B2:B3").Value = ((0,), (0,))
    ws.Range("E2").Value = 1
    ws.Range("E3").Formula = "=Params!A1"
    ws.Range("C2").Formula = "=B2-E2"
    ws.Range("C3").Formula = "=B3-$E$3"
    ws.Range("B5").Formula = "=C2^2+C3^2"
    ws.Range("D2").Formula = "=SUM(B2:B3)"
    solver_model(ws, "$B$5", 2, "$B$2:$B$3", [("$D$2", 1, "=2")], eng=1)
    f = s.run("modSolverEngine.TestHook_Compile", ws)
    check("the compiler binds the cells in between and keeps the inputs live",
          isinstance(f, str) and "LET(" in f and "'Smooth'!$E$2" in f and "'Smooth'!$E$3" in f, f)
    r = solve(s, ws, True)
    check("Smooth Nonlinear: 0.5 at (0.5, 1.5)",
          not isinstance(r, str) and r[0] in (0, 1) and near(r[2], 0.5, 1e-5)
          and near(r[4], 0.5, 1e-3) and near(r[5], 1.5, 1e-3), r)
    check("Keep: the cells show it", near(ws.Range("B2").Value2, 0.5, 1e-3), ws.Range("B2").Value2)
    check("the dialog's solve leaves no functions or names in the workbook", not fx_names(wb), fx_names(wb))

    # ---- the live formula: re-solves when an input changes
    r = s.run("modSolverEngine.TestHook_InsertLive", ws, ws.Range("H2"))
    check("live formula inserted", r == "ok", r)
    xl.Calculate()
    sm = summary(ws, "H2", 2)
    check("live formula: status 0/1, objective 0.5", sm.get("Status") in (0, 1) and near(sm.get("Objective"), 0.5, 1e-5), sm)
    prm.Range("A1").Value = 1.5                    # p = (0, 1.5) is inside x + y <= 2,
    ws.Range("E2").Value = 0                       # so the optimum is p itself, objective 0
    xl.Calculate()
    sm = summary(ws, "H2", 2)
    check("live formula follows its inputs: 0 at (0, 1.5)",
          near(sm.get("Objective"), 0, 1e-5) and near(sm.get("x1"), 0, 1e-3) and near(sm.get("x2"), 1.5, 1e-3), sm)
    names = [n.Name for n in wb.Names if n.Name.startswith("fx.")]
    check("the live formula's functions are installed in the workbook, with the version stamp",
          any(n.startswith("fx.SolveNonlinear") for n in names) and
          any(n.Name == "Solver_LibraryVersion" for n in wb.Names), names[:5])

    # ---- a spill: C2 = 2 * B2:B3 spills C2:C3; the objective uses C2 (its first cell) and C2#
    ws = sheet(wb, "Spill")
    ws.Range("B2:B3").Value = ((0,), (0,))
    ws.Range("C2").Formula2 = "=2*B2:B3"
    ws.Range("B5").Formula2 = "=0-(C2-2)^2-(INDEX(C2#,2)-4)^2"   # 0-: in Excel -(a)^2 is (-a)^2
    solver_model(ws, "$B$5", 1, "$B$2:$B$3", [], eng=1)
    r = solve(s, ws, True)
    check("spill references: 0 at (1, 2)",
          not isinstance(r, str) and r[0] in (0, 1) and near(r[2], 0, 1e-5)
          and near(r[4], 1, 1e-3) and near(r[5], 2, 1e-3), r)

    # ---- Evolutionary: needs bounds; 0 <= x <= 10 come from the constraints
    ws = sheet(wb, "Evo")
    ws.Range("B2").Value = 5
    ws.Range("B4").Formula = "=(B2-3)^2+1"
    solver_model(ws, "$B$4", 2, "$B$2", [("$B$2", 1, "=10")], eng=3)
    r = solve(s, ws, True)
    check("Evolutionary: 1 at x = 3", not isinstance(r, str) and r[0] in (0, 1, 3, 17)
          and near(r[2], 1, 1e-4) and near(r[4], 3, 1e-2), r)

    # ---- Nelder-Mead (XL Edge's own method name next to engine 1)
    ws = sheet(wb, "NM")
    ws.Range("B2:B3").Value = ((0,), (0,))
    ws.Range("B5").Formula = "=(B2-2)^2+(B3-1)^2"
    solver_model(ws, "$B$5", 2, "$B$2:$B$3", [], eng=1)
    ws.Names.Add(Name="xle_solver_method", RefersTo='="neldermead"', Visible=False)
    f = s.run("modSolverEngine.TestHook_Compile", ws)
    check("Nelder-Mead is chosen from xle_solver_method", "SolveNelderMead" in f, f[:60])
    r = solve(s, ws, True)
    check("Nelder-Mead: 0 at (2, 1)", not isinstance(r, str) and r[0] in (0, 1, 3)
          and near(r[2], 0, 1e-4) and near(r[4], 2, 1e-2) and near(r[5], 1, 1e-2), r)

    # ---- integer nonlinear
    ws = sheet(wb, "IntNL")
    ws.Range("B2").Value = 0
    ws.Range("B4").Formula = "=(B2-2.6)^2"
    solver_model(ws, "$B$4", 2, "$B$2", [("$B$2", 4, "=integer")], eng=1)
    r = solve(s, ws, True)
    check("integer nonlinear: x = 3", not isinstance(r, str) and r[0] in (0, 1, 14) and near(r[4], 3, 1e-6), r)

    # ---- a live Simplex LP formula (the LAMBDA form of fx.SolveLP)
    r = s.run("modSolverEngine.TestHook_InsertLive", wb.Worksheets("Wyndor"), wb.Worksheets("Wyndor").Range("H2"))
    xl.Calculate()
    sm = summary(wb.Worksheets("Wyndor"), "H2", 2)
    check("live Simplex LP formula: 36", r == "ok" and sm.get("Status") == 0 and near(sm.get("Objective"), 36), (r, sm))

    # ---- decisions in dollars: Solver LAMBDAs 0.9.1 kept the starting plan and called it solved
    # units = 35 * season * SQRT(ads + 3000), margin 9 a unit, all four quarters within a budget.
    # Best by algebra when the budget binds: (ads + 3000) is split in proportion to season^2.
    seasons, budget = (0.9, 1.1, 0.8, 1.2), 50000
    ssq = sum(q * q for q in seasons)
    best = 315 * ((budget + 12000) * ssq) ** 0.5 - budget
    ws = sheet(wb, "Dollars")
    ws.Range("A2:A5").Value = tuple((q,) for q in seasons)
    ws.Range("C2:C5").Formula = "=315*A2*SQRT(B2+3000)-B2"
    ws.Range("C7").Formula = "=SUM(C2:C5)"
    ws.Range("B7").Formula = "=SUM(B2:B5)"
    solver_model(ws, "$C$7", 1, "$B$2:$B$5", [("$B$7", 1, f"={budget}")], eng=1)
    for start in (10000, 0):
        ws.Range("B2:B5").Value = ((start,),) * 4
        r = solve(s, ws, False)
        check(f"decisions in dollars, from {start}: status 0 at the true best",
              not isinstance(r, str) and r[0] == 0 and near(r[2], best, 1e-6), (r, best))

    # ---- refusals
    ws = sheet(wb, "Refuse")
    ws.Range("B2").Value = 1
    ws.Range("B4").Formula = '=INDIRECT("B2")^2'
    solver_model(ws, "$B$4", 2, "$B$2", [], eng=1)
    r = solve(s, ws, True)
    check("INDIRECT is refused with a reason", isinstance(r, str) and "INDIRECT" in r, r)
    ws.Range("B4").Formula = '=SUMIF(B2:B3,">0")^2'
    ws.Range("B3").Value = 1
    solver_model(ws, "$B$4", 2, "$B$2:$B$3", [], eng=1)
    r = solve(s, ws, True)
    check("SUMIF over the variable cells is refused with a reason", isinstance(r, str) and "SUMIF" in r, r)


def main(xlam):
    with VbaSession(workbook=xlam, watchdog=600) as s:
        xl = s.xl
        check("Solver library is bundled at the expected version", s.run("modSolverLib.SolverBundleReady"))
        check("bundle holds all 23 functions", s.run("modSolverLib.SolverBundleCount") == 23,
              s.run("modSolverLib.SolverBundleCount"))
        # Excel's own hidden "_xlfn." / "_xlpm." / "_xlop." names are ignored: they appear while a
        # LAMBDA is defined, cannot be deleted from code, and are dropped on save.
        own = lambda book: [n.Name for n in book.Names if not n.Name.startswith(("_xlfn.", "_xlpm.", "_xlop."))]
        names_before = own(s.wb)

        wb = xl.Workbooks.Add()

        # ---- Wyndor: max, constant right sides; Keep
        ws = sheet(wb, "Wyndor")
        ws.Range("B2:B3").Value = ((0,), (0,))
        ws.Range("B5").Formula = "=3*B2+5*B3"
        ws.Range("D2").Formula = "=B2"
        ws.Range("D3").Formula = "=2*B3"
        ws.Range("D4").Formula = "=3*B2+2*B3"
        solver_model(ws, "$B$5", 1, "$B$2:$B$3",
                     [("$D$2", 1, "=4"), ("$D$3", 1, "=12"), ("$D$4", 1, "=18")])
        r = solve(s, ws, True)
        check("Wyndor solves (status 0)", not isinstance(r, str) and r[0] == 0, r)
        if not isinstance(r, str):
            check("Wyndor objective 36", near(r[2], 36), r[2])
            check("Wyndor x = (2, 6)", near(r[4], 2) and near(r[5], 6), r[4:])
        check("Keep: the variable cells hold the solution",
              near(ws.Range("B2").Value2, 2) and near(ws.Range("B3").Value2, 6),
              (ws.Range("B2").Value2, ws.Range("B3").Value2))
        check("Keep: the objective cell shows 36", near(ws.Range("B5").Value2, 36), ws.Range("B5").Value2)

        lib = s.wb.Worksheets("shtSolverLib")
        scratch = lib.Range("H1:AZ60").Value2
        check("the add-in's scratch area is left empty",
              all(v is None for row in scratch for v in row))
        check("no Solver functions are left defined in the add-in", own(s.wb) == names_before,
              own(s.wb)[:5])
        check("nothing is defined in the user's workbook",
              not [n.Name for n in wb.Names if n.Name.split("!")[-1].lower().startswith("fx.")])

        # ---- Restore: starting values come back exactly, a blank stays blank
        ws.Range("B2").Value = 1
        ws.Range("B3").ClearContents()
        r = solve(s, ws, False)
        check("Restore: status 0 again", not isinstance(r, str) and r[0] == 0, r)
        check("Restore: the cells are back as they were",
              ws.Range("B2").Formula == "1" and ws.Range("B3").Formula == "",
              (ws.Range("B2").Formula, ws.Range("B3").Formula))

        # ---- Value Of: objective must equal 30
        ws.Names("solver_typ").RefersTo = "=3"
        ws.Names("solver_val").RefersTo = "=30"
        r = solve(s, ws, True)
        ok = not isinstance(r, str) and r[0] == 0
        check("Value Of 30: solved", ok, r)
        if ok:
            x, y = r[4], r[5]
            check("Value Of 30: objective 30 and constraints hold",
                  near(3 * x + 5 * y, 30) and x <= 4 + TOL and 2 * y <= 12 + TOL and 3 * x + 2 * y <= 18 + TOL
                  and min(x, y) >= -TOL, (x, y))
        ws.Names("solver_typ").RefersTo = "=1"
        ws.Names("solver_val").RefersTo = "=0"

        # ---- Round trip: read, save as the dialog does, read again
        rt = s.run("modSolverModel.TestHook_ResaveModel", ws)
        want = "$B$5|1|0|$B$2:$B$3|True|lp|5|1000|$D$2 <= 4|$D$3 <= 12|$D$4 <= 18"
        check("model round trip (read, save, read) is unchanged", rt == want, rt)
        check("saved for Excel's Solver: engine 2 (Simplex LP)", name_text(ws, "solver_eng") == "=2",
              name_text(ws, "solver_eng"))
        check("saved for Excel's Solver: integer optimality as a fraction",
              name_text(ws, "solver_tol") == "=0.05", name_text(ws, "solver_tol"))
        forms = s.run("modSolverUI.TestHook_LoadForms", ws)
        check("every dialog form builds, and the main form saves the model back unchanged",
              forms == "ok|$B$5|1|$B$2:$B$3|3|lp|True|1000", forms)
        check("a name the dialog does not use is left alone (solver_tim)",
              name_text(ws, "solver_tim") == "=100", name_text(ws, "solver_tim"))

        # ---- Diet: min, >= rows, right side a range
        ws = sheet(wb, "Diet")
        ws.Range("B2:B3").Value = ((0,), (0,))
        ws.Range("B5").Formula = "=2*B2+3*B3"
        ws.Range("D2").Formula = "=B2+B3"
        ws.Range("D3").Formula = "=B2+3*B3"
        ws.Range("F2:F3").Value = ((4,), (6,))
        solver_model(ws, "$B$5", 2, "$B$2:$B$3", [("$D$2:$D$3", 3, "$F$2:$F$3")])
        r = solve(s, ws)
        check("Diet (min, >=, range right side): 9 at (3, 1)",
              not isinstance(r, str) and r[0] == 0 and near(r[2], 9) and near(r[4], 3) and near(r[5], 1), r)

        # ---- Integer
        ws = sheet(wb, "Integer")
        ws.Range("B2:B4").Value = ((0,), (0,), (0,))
        ws.Range("B6").Formula = "=5*B2+4*B3+3*B4"
        ws.Range("D2").Formula = "=2*B2+3*B3+B4"
        ws.Range("D3").Formula = "=4*B2+B3+2*B4"
        ws.Range("D4").Formula = "=3*B2+4*B3+2*B4"
        ws.Range("F2:F4").Value = ((5,), (11,), (8,))
        solver_model(ws, "$B$6", 1, "$B$2:$B$4",
                     [("$D$2:$D$4", 1, "$F$2:$F$4"), ("$B$2:$B$4", 4, "=integer")])
        r = solve(s, ws)
        check("Integer: 13 at (2, 0, 1)",
              not isinstance(r, str) and r[0] in (0, 14) and near(r[2], 13)
              and [round(v) for v in r[4:7]] == [2, 0, 1], r)

        # ---- Binary knapsack
        ws = sheet(wb, "Knapsack")
        ws.Range("B2:B4").Value = ((0,), (0,), (0,))
        ws.Range("B6").Formula = "=10*B2+13*B3+7*B4"
        ws.Range("D2").Formula = "=3*B2+4*B3+2*B4"
        solver_model(ws, "$B$6", 1, "$B$2:$B$4", [("$D$2", 1, "=6"), ("$B$2:$B$4", 5, "=binary")])
        r = solve(s, ws)
        check("Binary: 20 at (0, 1, 1)",
              not isinstance(r, str) and r[0] in (0, 14) and near(r[2], 20)
              and [round(v) for v in r[4:7]] == [0, 1, 1], r)

        # ---- Explicit lower bound beats "non-negative"
        ws = sheet(wb, "Bound")
        ws.Range("B2").Value = 0
        ws.Range("B4").Formula = "=B2"
        solver_model(ws, "$B$4", 2, "$B$2", [("$B$2", 3, "=-5")], neg=1)
        r = solve(s, ws)
        check("explicit lower bound -5 with non-negative ticked: x = -5",
              not isinstance(r, str) and r[0] == 0 and near(r[4], -5), r)

        # ---- Not linear: status 7, cells untouched
        ws = sheet(wb, "Curve")
        ws.Range("B2:B3").Value = ((1,), (2,))
        ws.Range("B5").Formula = "=B2*B3"
        ws.Range("D2").Formula = "=B2+B3"
        solver_model(ws, "$B$5", 1, "$B$2:$B$3", [("$D$2", 1, "=10")])
        r = solve(s, ws, True)
        check("a nonlinear model under Simplex LP: status 7", not isinstance(r, str) and r[0] == 7, r)
        check("... and the variable cells are unchanged",
              ws.Range("B2").Value2 == 1 and ws.Range("B3").Value2 == 2)

        # ---- the same model under Smooth Nonlinear: max x*y, x + y <= 10 -> 25 at (5, 5)
        ws.Names("solver_eng").RefersTo = "=1"
        r = solve(s, ws, True)
        check("Smooth Nonlinear on the same sheet: 25 at (5, 5)",
              not isinstance(r, str) and r[0] in (0, 1) and near(r[2], 25, 1e-5)
              and near(r[4], 5, 1e-3) and near(r[5], 5, 1e-3), r)
        ws.Range("B2:B3").Value = ((1,), (2,))

        # ---- A model problem is reported, not attempted
        ws.Names("solver_eng").RefersTo = "=2"
        ws.Range("B3").Formula = "=B2*2"
        r = solve(s, ws, True)
        check("a variable cell holding a formula is refused", isinstance(r, str) and "formula" in r, r)

        phase7(s, wb)
        wb.Close(False)
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else
                  os.path.join(os.environ.get("XLEDGE_TEST_DIST") or os.path.join(PROJECT, "dist-test"),
                               "main", "XL Edge.xlam")))
