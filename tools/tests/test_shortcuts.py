r"""
The shortcut keys each user chooses (Settings > Shortcuts): defaults, custom keys, damaged text, a key
used twice, every key handed back, and settings that come from 2.46.

Excel cannot be asked what a key does, so Application.OnKey is replaced by a recorder in a copy of the
add-in. tools\tests\undo_keys.py presses a real Ctrl-Shift-1.

    python tools\tests\test_shortcuts.py [built TEST .xlam, default dist-test\main\XL Edge.xlam]
"""
import re, sys
from macrotest import DEFAULT, VbaSession, check, finish

CODE = r'''
Option Explicit
Public gKeys As Object
Public Sub zzKey(ByVal key As String, Optional ByVal proc As String)
    If gKeys Is Nothing Then Set gKeys = CreateObject("Scripting.Dictionary")
    If Len(proc) = 0 Then
        If gKeys.Exists(key) Then gKeys.Remove key
    Else
        gKeys(key) = Mid$(proc, InStrRev(proc, "!") + 1)
    End If
End Sub
Public Function Keys() As String
    Dim k As Variant, s As String
    If Not gKeys Is Nothing Then
        For Each k In gKeys.Keys
            s = s & Mid$(k, 3) & "=" & gKeys(k) & ";"
        Next k
    End If
    Keys = s
End Function
Public Function Parse(ByVal s As String) As String
    Parse = Join(modShortcuts.ParseShortcutKeys(s), ",")
End Function
Public Function Form(ByVal what As String, ByVal a As Long, ByVal b As Long) As String
    Dim f As frmXLEdgeSettings, k As Object, i As Long
    Set f = New frmXLEdgeSettings
    Set k = f.Controls("fraKeys").Controls
    Select Case what
        Case "pick": k("cboKey" & a).ListIndex = b
        Case "reset": k("cboKey" & a).ListIndex = b: f.OnFlatButton "resetkeys"
        Case "off": k("chkShortcuts").Value = False
        Case "on": k("chkShortcuts").Value = True
    End Select
    modShortcuts.NoteKeysInUse
    f.OnFlatButton "save"
    For i = 1 To 10
        Form = Form & k("cboKey" & i).ListIndex & ","
    Next i
    Form = f.Saved & "|" & k("lblKeyProblem").Caption & "|" & Form
    If f.Saved Then modFinancial_Standards.CreateShortcuts
    Unload f
End Function
Public Sub Forget()
    ' what an unhandled error does to modShortcuts' memory
    modShortcuts.zzForget
End Sub
'''
DEFAULTS = "1=ToggleNumberFormats2;3=ToggleDateFormats2;R=FillRight2;D=FillDown2;U=ToggleFormulaBar2;"


def main(xlam=None):
    with VbaSession(workbook=xlam or DEFAULT, watchdog=90) as s:
        comps = s.wb.VBProject.VBComponents
        for name in ("modShortcuts", "modFinancial_Standards"):
            m = comps(name).CodeModule
            t = re.sub(r"Application\.OnKey\b", "zzTest.zzKey", m.Lines(1, m.CountOfLines))
            if name == "modShortcuts":
                t += '\nPublic Sub zzForget()\nmTaken = ""\nEnd Sub\n'
            m.DeleteLines(1, m.CountOfLines)
            m.AddFromString(t)
        t = comps.Add(1)
        t.Name = "zzTest"
        t.CodeModule.AddFromString(CODE)
        keys = lambda: s.run("zzTest.Keys")                             # noqa: E731
        start = lambda: s.run("modFinancial_Standards.CreateShortcuts")  # noqa: E731
        store = lambda v: s.run("AddInStorage.SetConstant", "SHORTCUT_KEYS", v)   # noqa: E731

        start()
        check("out of the box: 1, 3, R, D and U", keys() == DEFAULTS, keys())
        procs = re.findall(r"=(\w+);", DEFAULTS) + ["ToggleNumberScale2", "ToggleFontSize2", "ToggleFonts2", "ToggleFontColors2", "ToggleFillColors2"]
        code = "".join(comps(n).CodeModule.Lines(1, comps(n).CodeModule.CountOfLines) for n in ("modFinancial_Standards", "modProductivity_Code"))
        bad = [p for p in procs if not re.search(rf"(?m)^(?:Public )?Sub {p}\(\)", code)]
        check("all ten macros exist and take no argument", not bad, bad)

        d = s.run("zzTest.Parse", "")
        check("defaults when nothing is stored", d == "1,3,R,D,U,,,,,", d)
        for label, text in (("nonsense", "hello"), ("a key used twice", "NUMFMT=1;DATES=1"), ("a macro name", "NUMFMT=Evil!Macro"),
                            ("a key that is not offered", "NUMFMT={F1}"), ("unknown commands only", "EVIL=1;OTHER=2"), ("just separators", ";=;=1;")):
            check(f"damaged text gives the defaults: {label}", s.run("zzTest.Parse", text) == d, s.run("zzTest.Parse", text))
        check("all off is a choice, not damage", s.run("zzTest.Parse", "NUMFMT=;DATES=") == ",,,,,,,,,")
        check("spaces and small letters are read", s.run("zzTest.Parse", " numfmt = q ; EVIL=1") == "Q,,,,,,,,,", s.run("zzTest.Parse", " numfmt = q ; EVIL=1"))

        r = s.run("zzTest.Form", "pick", 2, 5)
        check("Settings: dates moved to 5, and 3 goes back to Excel", r.startswith("True||") and keys() == DEFAULTS.replace("3=ToggleDateFormats2;", "").replace("R=", "5=ToggleDateFormats2;R=", 1)
              , (r, keys()))
        before = keys()
        r = s.run("zzTest.Form", "pick", 6, 1)
        check("Settings: a key used twice is refused, naming both", r.startswith("False|Ctrl-Shift-1 is chosen twice: Toggle Number Formats and Toggle Number Scale") and keys() == before, r)
        s.run("zzTest.Form", "off", 0, 0)
        check("Settings: switched off hands every key back", keys() == "", keys())
        s.run("zzTest.Form", "on", 0, 0)
        check("Settings: switched on again keeps the chosen keys", keys() == before, keys())
        s.run("zzTest.Form", "reset", 1, 9)
        check("Settings: Reset to defaults", keys() == DEFAULTS, keys())

        s.run("zzTest.Forget")
        s.run("zzTest.Form", "pick", 1, 9)
        check("after an unhandled error the old keys are still handed back", keys() == DEFAULTS.replace("1=", "9="), keys())
        s.run("zzTest.Forget"); s.run("modFinancial_Standards.DeleteShortcuts")
        check("unloading hands every key back", keys() == "", keys())

        store("rubbish"); start()
        check("rubbish in the settings file: defaults", keys() == DEFAULTS, keys())
        r = s.run("modSupport.SupportInfoText", False)
        check("support info lists the keys", "Ctrl-Shift: 1 Toggle Number Formats, 3 Toggle Date Formats, R Fill" in r, r[:600])

        # a table as 2.46 had it, without the new row
        lo = s.wb.Worksheets("shtReference").ListObjects("tblConstants")
        check("the new setting is the last row of the table", lo.ListRows(lo.ListRows.Count).Range.Cells(1, 1).Value == "SHORTCUT_KEYS")
        last = lo.ListRows(lo.ListRows.Count).Range              # another table is below: shrink, don't delete
        top = lo.Range.Address.split(":")[0]
        lo.Resize(s.wb.Worksheets("shtReference").Range(f"{top}:$E${last.Row - 1}")); last.ClearContents()
        s.run("AddInStorage.InvalidateCache"); start()
        check("no row for the keys at all: defaults", keys() == DEFAULTS, keys())
        r = s.run("zzTest.Form", "pick", 6, 2)
        check("... and Save adds the row", r.startswith("True") and "2=ToggleNumberScale2" in keys(), (r, keys()))
    return finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else None))
