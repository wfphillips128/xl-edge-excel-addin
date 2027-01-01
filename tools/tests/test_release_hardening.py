r"""
A RELEASE build (tools\build.py without XLEDGE_TESTS) must give a worksheet no way in:
  - no test hooks at all (they are stripped by the build);
  - the add-in's functions cannot be called from a cell (Option Private Module, and
    FromCell guards in the modules that cannot be private);
  - its own code paths still work (Application.Run reaches private modules).
From the security review of 2026-11-28: a macro-free .xlsx could otherwise call
=TestHook_Begin(...) or =CompanyList() from a cell.

    python tools\tests\test_release_hardening.py [release .xlam, default dist\main\XL Edge.xlam]
"""
import os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
from vbatest import VbaSession                    # noqa: E402

PROJECT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
FAILS = []
NAME_ERROR = -2146826259                          # what a cell holding #NAME? returns through COM


def check(label, ok, detail=""):
    print(f"  [{'PASS' if ok else 'FAIL'}] {label}{('  ' + str(detail)) if detail and not ok else ''}", flush=True)
    if not ok:
        FAILS.append(label)


def main(xlam):
    with VbaSession(workbook=xlam) as s:
        vbp = s.wb.VBProject
        hooks = [c.Name for c in vbp.VBComponents if c.CodeModule.CountOfLines
                 and "TestHook_" in c.CodeModule.Lines(1, c.CodeModule.CountOfLines)]
        check("no TestHook_ code anywhere in the release build", not hooks, hooks)
        try:
            s.run("modUpdate.TestHook_Begin", "")
            callable_ = True
        except Exception:
            callable_ = False
        check("modUpdate.TestHook_Begin does not exist", not callable_)

        footer_before = s.run("AddInStorage.ConstantValue", "myFooter")
        wb = s.xl.Workbooks.Add()
        ws = wb.Worksheets(1)
        # What a hostile, macro-free workbook might put in its cells. Each must get
        # nothing back (#NAME?, empty, 0 or FALSE) and change nothing.
        formulas = ["=CompanyList()", "=ConstantValue(\"myFooter\")", "=ConstantKeys()", "=LambdaCount()",
                    "=LambdaFormula(\"fxZScore\")", "=SupportInfoText()", "=SettingsFolder()",
                    "=Sha256File(\"C:\\Windows\\win.ini\")", "=CheckForUpdate(FALSE)",
                    "=ImportSettingsFrom(\"x.xlsx\",\"\")", "=TakeOverFromOlder()", "=StateText()",
                    "=SetConstant(\"myFooter\",\"pwned\")", "=DeleteLambda(\"fxZScore\")",
                    # 2.43: Public Functions in the modules without Option Private Module.
                    # GetSelectionRange would answer TRUE for a cell reference if unguarded.
                    "=GetSelectionRange(B1)", "=McRemoveFromLambdaLibrary(0,\"\")",
                    # LAMBDA Solver: FromCell guards. (Its functions that take a Worksheet
                    # cannot be called from a cell at all: Excel answers #VALUE! before any code runs.)
                    "=SolverBundleReady()", "=SolverBundleCount()",
                    # Workbook Analysis: private modules, so the names do not exist for a cell.
                    "=CountOf(1)", "=SheetNames()", "=Reconciliation()", "=ScopeText()",
                    # Model Map: private modules too.
                    "=MapReady()", "=MapStat(1,1)", "=MapMarkerAt(1,1,1)", "=MapReading(0)", "=MapChecks()",
                    # 2.47: Undo, shortcuts, Reconcile and prompts: FromCell guards.
                    "=UndoTitle()", "=KeysTaken()", "=ShortcutsInUse()", "=ReconKeys()",
                    "=AskText(\"a\",\"b\",\"c\",\"d\")", "=AskNumber(\"a\",\"b\",\"c\",1)", "=AskChoice(\"a\",\"b\",\"c\",1)",
                    "=ConfirmWithoutUndo(\"a\",\"b\")", "=Remember(\"a\",B1,1)", "=RememberSelection(\"a\",1)", "=AddToUndo(B1,1)",
                    "=ReconcileLists(B1:C9,1,0,2,B1:C9,1,0,2,0,FALSE,TRUE,FALSE)"]
        lambdas_before = s.run("AddInStorage.LambdaCount")
        for i, f in enumerate(formulas, start=1):
            ws.Cells(i, 1).Formula = f
        s.xl.Calculate()
        for i, f in enumerate(formulas, start=1):
            v = ws.Cells(i, 1).Value
            check(f"cell {f} gets nothing back", v in (NAME_ERROR, "", 0, 0.0, False, None), v)
        wb.Close(False)
        check("a cell could not change a setting (=SetConstant)",
              s.run("AddInStorage.ConstantValue", "myFooter") == footer_before)
        check("a cell could not delete a LAMBDA (=DeleteLambda)", s.run("AddInStorage.LambdaExists", "fxZScore"))
        check("a cell could not empty the LAMBDA library (=McRemoveFromLambdaLibrary)",
              s.run("AddInStorage.LambdaCount") == lambdas_before)

        # The add-in's own calls still work through Application.Run
        check("Application.Run still reaches a private module (AddInStorage.LambdaCount)",
              isinstance(s.run("AddInStorage.LambdaCount"), int))
        check("Application.Run still reaches modEdition.EditionName", s.run("modEdition.EditionName") == "Main")
    print("ALL PASSED" if not FAILS else f"{len(FAILS)} FAILED")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main(os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else
                  os.path.join(PROJECT, "dist", "main", "XL Edge.xlam")))
