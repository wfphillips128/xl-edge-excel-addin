r"""
Undo for XL Edge commands: run each command on a sheet full of things that are easy to lose, take it
back, and compare every cell with how it was (formula, value, type, formats, sizes).

    python tools\tests\test_undo.py [built TEST .xlam, default dist-test\main\XL Edge.xlam] [part]

It runs in four parts at the same time, each in its own Excel: the commands in three, the rest in "D".
"""
import subprocess, sys, time
from macrotest import CommandSession, DEFAULT, check, finish

ALL = "A1:G24"
# command, selection, answers
COMMANDS = [
    ("MultiplyBy1000", "A1:E9", {}), ("DivideBy1000", "B:B", {}), ("MultiplyByUserInput", "B1:B8", dict(answer=3)),
    ("DivideByUserInput", "B1", dict(answer=3)), ("FormatSelectedColumns", "A1:C4", dict(answer=3)),
    ("FormatSelectedColumns", "B2", dict(answer=8, choice=2)), ("ColumnWidthsPaste", "B1:C1", dict(pick="F1")),
    ("ExactFormulaCopy", "C1:E6", dict(pick="D18")), ("ExactFormulaCopy", "C1:C4", dict(pick="A1")), ("ExactFormulaCopy", "E1:E2", dict(pick="G1")),
    ("ChangeSumToSubTotal", "A1:E9", {}), ("InsertCompanyName", "A4", {}), ("FormatLightUnderlinetoSelectedRange", "B2:C5", {}),
    ("UnmergeSelectedSheets", "A1", {}), ("UnmergeAllSheets", "A1", {}), ("UnmergedCellsToCenterAcross", "A1", {}),
    ("Wrap_with_Round", "A1:E9", dict(answer=2)), ("Wrap_with_Error", "C1:D4", dict(answer=0)), ("Wrap_Parenthesis", "C1:D4", {}),
    ("Wrap_Flip_Sign", "C1", {}), ("ChangeSignforInputCells", "A1:E9", {}), ("RemoveNegativeSigns", "B:B", {}),
    ("InsertSymbol", "A1:B8", dict(answer=1)), ("Change_Formula_Absolute", "A1:E9", {}), ("Change_Formula_Relative", "C2", {}),
    ("replaceBlankWithZero", "A1:G10", {}), ("removeChar", "A1:C9", dict(answer="e")), ("RemoveSpaces", "A1:A9", {}),
    ("FillBlankCellsWithValue", "B1:G9", dict(answer="x")), ("AddPrefix", "A1:C9", dict(answer="P")), ("AddSuffix", "A:A", dict(answer="1")),
    ("RemovePrefix", "A1:A9", dict(answer="0")), ("RemoveSuffix", "A1:A9", dict(answer="3")), ("ConvertSentenceCase", "A1:C9", {}),
    ("ConvertProperCase", "A1:C9", {}), ("ConvertLowerCase", "A1:C9", {}), ("ConvertUpperCase", "A1:C9", {}), ("ToggleCase", "A4:A5", {}),
    ("RemoveFormulasfromSelection", "C1:E6", {}), ("RemoveFormulasfromSelection", "C3", {}), ("RemoveFormulasfromWorksheet", "A1", {}),
    ("RemoveFormulasfromWorkbook", "A1", {}), ("SetRowHeights", "A5:A9", {}), ("SetColumnWidths", "B1", {}),
    ("SetRowHeightsWorksheet", "A1", {}), ("SetColumnWidthsWorksheet", "A1", {}), ("ListFormulaToLeft", "F1", {}),
    ("ListFormulaToLeftSelection", "D1:D6", {}), ("ListFormulaToLeftSelection", "F1:F3", {}), ("CenterAcrossSelectionCode", "A4:C8", {}), ("RemoveSameSheetReferences", "A1", {}),
    ("ToggleNumberFormats", "A1:C9", {}), ("ToggleNumberScale", "B1:B4", {}), ("ToggleDateFormats", "B5", {}), ("BinaryFormatCycle", "B1:B3", {}),
    ("FillRight", "A17", {}), ("FillDown", "A17", {}), ("AlignCycle", "A4", {}), ("ToggleFontSize", "A1:C9", {}), ("ToggleFonts", "A1:C9", {}),
    ("ToggleIndents", "A3:B8", {}), ("ToggleFontsMaster", "A1", {}), ("ToggleFontColors", "A1:C9", {}), ("ToggleFillColors", "A1:C9", {}),
    ("RemoveSpecialFormatting", "A1:E9", {}), ("RemoveBorders", "B4:C5", {}), ("FinancialFontColorCoding", "A1", {}),
    ("FinancialFontColorCoding2", "A1", {}), ("AutoColorSelection", "A1:E9", {}), ("AutoBlueBlackSelection", "A1:E9", {}),
]
NOT_UNDOABLE = {"RemoveEmptyRows", "ClearExcessRowsAndColumns", "ExcelShrinkFile", "DeleteCustomStyles_Workbook", "StandardPageSetup",
                "Switch_Landscape", "Switch_Portrait", "ClearFooters", "UpdateLeftFooter", "UpdateRightFooter", "FormatPTDataFields",
                "CopySelectedWorksheetsToNewWorkbook"}
CHANGES_NOTHING = {"ShowStartupPath", "ShowAddInLocation", "SpeakCellContents", "Ribbon_OpenVBAEditor", "ShowMacroDialog", "ToggleFormulaBar", "ToggleGrid"}


def main(xlam=None):
    """All four parts side by side; their output in order."""
    runs = [subprocess.Popen([sys.executable, __file__, xlam or DEFAULT, p], stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                             text=True, encoding="utf-8", errors="replace") for p in "ABCD"]
    texts = [r.communicate()[0] for r in runs]
    for p, x in zip("ABCD", texts):
        print(f"--- part {p}\n{x.replace('ALL PASSED', 'part passed')}", end="")
    bad = [p for p, r in zip("ABCD", runs) if r.returncode]
    print("ALL PASSED" if not bad else f"FAILED in part {', '.join(bad)}")
    return 1 if bad else 0


def commands(xlam, part):
    with CommandSession(xlam, watchdog=200) as s:
        check("the add-in compiles", s.compiled)
        missing = set(s.commands) - {c for c, _, _ in COMMANDS} - NOT_UNDOABLE - CHANGES_NOTHING
        check("every ribbon command in these modules is accounted for", not missing, sorted(missing))
        s.scene()
        before = s.look(ALL)
        idle = []
        for name, sel, kw in COMMANDS['ABC'.index(part)::3]:
            s.go(name, sel, **kw)
            changed = s.look(ALL)
            title = s.run("modUndo.UndoTitle")
            said = s.boxes()
            if changed == before:
                idle.append(f"{name} {sel}: {said}")
                continue
            s.undo()
            now = s.look(ALL)
            diff = [(a, b) for a, b in zip(before, now) if a != b]
            said = s.boxes()
            ok = check(f"undo {name} on {sel}", bool(title) and not diff and not said, "")
            if not ok:
                print("        title:", repr(title), " said:", said[:200])
                for a, b in diff[:3]:
                    print("        was", a, "\n        now", b)
                s.scene()
                before = s.look(ALL)
        check("every command in the list changed something", not idle, idle)

    return finish()


def rest(xlam):
    with CommandSession(xlam, watchdog=120) as s:
        # ---- several sheets at once
        s.scene(); two = s.book.Worksheets.Add(After=s.ws); two.Name = "Two"; s.scene(two)
        b2 = s.look(ALL); s.ws.Activate(); b1 = s.look(ALL)
        for name in ("RemoveFormulasfromWorkbook", "UnmergeAllSheets"):
            s.go(name); s.undo()
            n1 = s.look(ALL); two.Activate(); n2 = s.look(ALL); s.ws.Activate()
            check(f"undo {name} on two sheets", n1 == b1 and n2 == b2 and not [x for x in [s.boxes()] if "not exactly" in x])

        # ---- the same toggle several times is one step
        s.scene(); before = s.look(ALL)
        for _ in range(4):
            s.go("ToggleNumberFormats", "B1:C6")
        s.undo()
        check("four presses of a toggle are one step back", s.look(ALL) == before)
        s.undo()
        check("a second Undo has nothing to do and says so", "nothing to put back" in s.boxes() and s.look(ALL) == before)

        # ---- cells changed afterwards
        s.go("MultiplyBy1000", "B1:B2"); s.ws.Range("B1").Value = 77
        s.run("zzTest.Answers", "A1", "", 1, True); s.undo(); said = s.boxes()
        check("cells changed since: asks, and No leaves them", "were changed after" in said and s.ws.Range("B1").Value == 77.0 and s.ws.Range("B2").Value == 2500.0, said)
        s.run("zzTest.Answers", "A1", "", 1, False); s.undo(); s.boxes()
        check("cells changed since: Yes puts them back", s.look(ALL) == before)

        # ---- a command that changes nothing does not replace the earlier undo
        s.go("MultiplyBy1000", "B1:B2"); s.go("ChangeSumToSubTotal", "B1"); s.boxes()
        check("a command that changed nothing keeps the earlier Undo", s.run("modUndo.UndoTitle") == "Multiply by 1000", s.run("modUndo.UndoTitle"))
        s.undo()
        check("   and that one still works", s.look(ALL) == before)

        # ---- protected or gone
        s.go("MultiplyBy1000", "B1:B2"); s.ws.Protect(); s.undo(); said = s.boxes(); s.ws.Unprotect()
        check("a protected sheet: explains and stops", "is protected" in said, said)
        s.undo(); s.boxes()
        two.Activate(); two.Range("B1").Select(); s.run("zzGo.Go", "MultiplyBy1000"); s.xl.DisplayAlerts = False; two.Delete(); s.undo(); said = s.boxes()
        check("a deleted sheet: explains and stops", "no longer open" in said, said)

        # ---- size and speed
        s.ws.Activate(); s.ws.Cells.Clear()
        s.ws.Range("A1:J20000").Value = 2
        t = time.time(); s.go("MultiplyBy1000", "A1:J20000"); t1 = time.time() - t
        t = time.time(); s.undo(); t2 = time.time() - t
        check("200,000 numbers: multiplied and taken back", s.ws.Range("J20000").Value == 2.0 and not s.boxes())
        t = time.time(); s.go("ToggleNumberFormats", "A:J"); t3 = time.time() - t
        print(f"        200,000 cells: command {t1:.1f}s, undo {t2:.1f}s;  toggle on ten whole columns {t3:.2f}s")
        check("a toggle on whole columns stays quick", t3 < 1.5, t3)
        s.boxes(); s.go("FillBlankCellsWithValue", "T:T", answer="0", no=True); said = s.boxes()
        check("filling an empty column: says there is no Undo, and No leaves it", "1,048,576" in said and s.ws.Range("T9").Value is None, said)
        s.ws.Range("K1:P40000").Value = 2; s.boxes()
        s.go("MultiplyBy1000", "A1:P40000", no=True); said = s.boxes()
        check("too many cells: says so first, and No leaves them", "cannot be undone this time" in said and s.ws.Range("K1").Value == 2.0, said)
        s.go("MultiplyBy1000", "A1:P40000"); s.boxes()
        check("   Yes goes ahead, with no Undo offered", s.ws.Range("P40000").Value == 2000.0 and s.run("modUndo.UndoTitle") == "", s.run("modUndo.UndoTitle"))
    return finish()


if __name__ == "__main__":
    if len(sys.argv) > 2:
        sys.exit(rest(sys.argv[1]) if sys.argv[2] == "D" else commands(sys.argv[1], sys.argv[2]))
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else None))
