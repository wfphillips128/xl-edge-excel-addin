r"""
The everyday commands change only the selected cells, and what they write means what it meant before.
Every check here is a fault found in 2.46 or a neighbor of one.

    python tools\tests\test_productivity.py [built TEST .xlam, default dist-test\main\XL Edge.xlam]
"""
import sys
from macrotest import CommandSession, check, finish


def main(xlam=None):
    with CommandSession(xlam) as s:
        check("the add-in compiles", s.compiled)
        ws = s.ws

        def put(addr, rows):
            ws.Cells.Clear()
            ws.Range(addr).Formula2 = rows

        def col(addr):
            v = ws.Range(addr).Formula2
            return [r[0] for r in v] if isinstance(v, tuple) else [v]

        six = (("1",), ("2",), ("=A1+A2",), ("4",), ("5",), ("6",))
        put("A1:A6", six); s.go("MultiplyBy1000", "A1:A6")
        check("multiply: numbers on both sides of a formula", col("A1:A6") == ["1000", "2000", "=A1+A2", "4000", "5000", "6000"], col("A1:A6"))
        put("A1:A6", six); s.go("MultiplyBy1000", "A1")
        check("multiply: one cell selected changes one cell", col("A1:A6") == ["1000", "2", "=A1+A2", "4", "5", "6"], col("A1:A6"))
        put("A1:A6", six); s.go("DivideByUserInput", "A:A", answer=4)
        check("divide: a whole column", col("A1:A6") == ["0.25", "0.5", "=A1+A2", "1", "1.25", "1.5"], col("A1:A6"))
        put("A1:A6", six); ws.Range("C1").Value = 3; s.go("MultiplyBy1000", "A1:A2,C1")
        check("multiply: two separate blocks", col("A1:A2") + col("C1") == ["1000", "2000", "3000"])
        put("A1:A2", (("46000",), ("5",))); ws.Range("A1").NumberFormat = "m/d/yyyy"; s.go("MultiplyBy1000", "A1:A2")
        check("multiply: dates are left alone", [r[0] for r in ws.Range("A1:A2").Value2] == [46000, 5000])
        put("A1:A2", (("1.23456789",), ("x",))); ws.Range("A1").NumberFormat = "$0.00"; s.go("MultiplyBy1000", "A1")
        check("multiply: currency cells keep all their decimals", abs(ws.Range("A1").Value2 - 1234.56789) < 1e-9, ws.Range("A1").Value2)

        def text(vals):
            ws.Cells.Clear()
            for i, v in enumerate(vals, 1):
                ws.Cells(i, 1).Value = v

        text([" x  y ", "'00123", "' 00456", "b "]); s.go("RemoveSpaces", "A1:A4")
        check("trim: codes with leading zeros stay text", [r[0] for r in ws.Range("A1:A4").Value2] == ["x y", "00123", "00456", "b"],
              ws.Range("A1:A4").Value2)
        text([" x ", " y "]); s.go("RemoveSpaces", "A1")
        check("trim: one cell", [r[0] for r in ws.Range("A1:A2").Value2] == ["x", " y "])
        text(["abc", "'00123", "'jan 5", "'true", "'1234567890123456789"]); ws.Range("A6").Formula = '="t"&"x"'
        s.go("ConvertUpperCase", "A1:A6")
        v = [r[0] for r in ws.Range("A1:A6").Value2]
        check("upper case: text stays text, formulas stay formulas",
              v == ["ABC", "00123", "JAN 5", "TRUE", "1234567890123456789", "tx"] and ws.Range("A6").Formula == '="t"&"x"', v)
        text(["AB-7", "x"]); s.go("AddPrefix", "A1", answer="Z")
        check("add prefix: one cell", [r[0] for r in ws.Range("A1:A2").Value2] == ["ZAB-7", "x"])
        text(["AC007", "AC12"]); s.go("RemovePrefix", "A1:A2", answer="AC")
        check("remove prefix: 007 stays a code, 12 is a number", [r[0] for r in ws.Range("A1:A2").Value2] == ["007", 12.0], ws.Range("A1:A2").Value2)
        for start, want in (("one two", "One two"), ("One two", "One Two"), ("One Two", "ONE TWO"), ("ONE TWO", "one two")):
            text([start]); s.go("ToggleCase", "A1")
            check(f"toggle case: {start} > {want}", ws.Range("A1").Value == want, ws.Range("A1").Value)
        text(["'00123", 5]); s.go("ChangeSignforInputCells", "A1:A2")
        check("change sign: a text code is not a number", [r[0] for r in ws.Range("A1:A2").Value2] == ["00123", -5.0], ws.Range("A1:A2").Value2)

        text(["x", None, "y"]); ws.Range("C5").Value = 1; s.go("replaceBlankWithZero", "A2")
        check("blanks to zero: one cell", [ws.Range(a).Value for a in ("A2", "B1", "B2", "C1")] == [0.0, None, None, None])
        text(["x", None, "y"]); s.go("FillBlankCellsWithValue", "A1:A3", answer="0")
        check("fill blanks with a typed 0", ws.Range("A2").Value == 0.0 and ws.Range("B2").Value is None, ws.Range("A2").Value)
        ws.Cells.Clear(); s.go("FillBlankCellsWithValue", "H40:H41", answer="n/a")
        check("fill blanks beyond the used cells", [r[0] for r in ws.Range("H40:H41").Value] == ["n/a", "n/a"])

        put("A1:A2", (("=SUM(B1:B2)",), ("=SUM(B1:B3)",))); s.go("ChangeSumToSubTotal", "A1")
        check("SUM to SUBTOTAL: one cell", col("A1:A2") == ["=SUBTOTAL(9,B1:B2)", "=SUM(B1:B3)"], col("A1:A2"))
        ws.Cells.Clear(); ws.Range("A1").Formula2 = "=SEQUENCE(3)*2"; s.go("Wrap_with_Round", "A1:A3", answer=0)
        check("wrap: a dynamic array still spills", ws.Range("A1").Formula2 == "=ROUND(SEQUENCE(3)*2,0)" and ws.Range("A3").Value == 6.0,
              (ws.Range("A1").Formula2, ws.Range("A3").Value))
        ws.Cells.Clear(); ws.Range("A1").Formula2 = "=SEQUENCE(3)*B1"; s.go("Change_Formula_Absolute", "A1:A3")
        check("absolute refs: a dynamic array still spills", ws.Range("A1").Formula2 == "=SEQUENCE(3)*$B$1" and ws.Range("A3").Value == 0.0, ws.Range("A1").Formula2)
        s.go("Change_Formula_Relative", "A1:A3")
        check("relative refs", ws.Range("A1").Formula2 == "=SEQUENCE(3)*B1", ws.Range("A1").Formula2)
        ws.Cells.Clear(); ws.Range("A1:A3").FormulaArray = "=ROW(A1:A3)"; s.boxes(); s.go("Wrap_Parenthesis", "A1:A3"); b = s.boxes()
        check("wrap: old arrays are left alone, and it says so", ws.Range("A1").HasArray and "left alone" in b, b)

        ws.Cells.Clear(); ws.Range("A1").Formula2 = "=SEQUENCE(3)*2"; ws.Range("C1").Formula = '=TEXT(7,"00000")'; ws.Range("D1").Formula = "=1+1"
        s.go("RemoveFormulasfromSelection", "C1")
        check("remove formulas: one cell, and the text 00007 stays text", ws.Range("C1").Value2 == "00007" and not ws.Range("C1").HasFormula and ws.Range("D1").HasFormula)
        s.go("RemoveFormulasfromWorksheet")
        check("remove formulas: every result of a dynamic array is kept", [r[0] for r in ws.Range("A1:A3").Value] == [2, 4, 6]
              and not ws.Range("A1").HasFormula, ws.Range("A1:A3").Value)

        other = s.book.Worksheets.Add(After=ws); other.Name = "OldData"; ws.Activate(); ws.Cells.Clear()
        ws.Range("A1").Formula = "=Data!B1+OldData!B1"; ws.Range("A2").Formula = '="Data!B1"&Data!$B$2'
        s.go("RemoveSameSheetReferences")
        check("same-sheet refs: a longer sheet name and quoted text are left alone", col("A1:A2") == ["=B1+OldData!B1", '="Data!B1"&$B$2'], col("A1:A2"))

        ws.Cells.Clear(); ws.Range("A1").Formula = "=1+5"; ws.Range("B1").Formula = "=2+5"; s.go("AutoColorSelection", "A1")
        check("auto color: only the selected cell", ws.Range("A1").Font.Color == 250 + 98 * 256 + 28 * 65536 and ws.Range("B1").Font.ColorIndex == 1, ws.Range("B1").Font.ColorIndex)
        ws.Cells.Clear(); ws.Range("A1:A3").Value = 1; ws.Range("C9").Value = 1
        s.go("FormatSelectedColumns", "A1", answer=3, choice=1)
        check("format column: selected cells only", "%" in ws.Range("A1").NumberFormat and ws.Range("A2").NumberFormat == "General")
        s.go("FormatSelectedColumns", "A1", answer=9, choice=2)
        check("format column: whole column, used rows", ws.Range("A9").NumberFormat == "0000" and ws.Range("C9").NumberFormat == "General", ws.Range("A9").NumberFormat)
        ws.Cells.Clear(); ws.Range("A1").Formula2 = "=SEQUENCE(2)"; ws.Range("B1").Formula = "=C1"
        s.go("ExactFormulaCopy", "A1:B2", pick="E1")
        check("exact copy: references as written, dynamic arrays spill", ws.Range("F1").Formula == "=C1" and ws.Range("E1").Formula2 == "=SEQUENCE(2)" and ws.Range("E2").Value == 2.0,
              (ws.Range("F1").Formula, ws.Range("E2").Value))
        s.boxes()
    return finish()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else None))
