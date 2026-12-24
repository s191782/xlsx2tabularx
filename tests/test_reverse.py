import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from xlsx2tex import tabularx_to_excel


class ReverseConversionTests(unittest.TestCase):
    def test_formatting_escaping_and_merges(self):
        latex = r"""
\begin{tabularx}{\textwidth}{XXXX}
    \toprule
    \textbf{A} & \textcolor[HTML]{FF0000}{Red} & \cellcolor[HTML]{00FF00}Green & \underline{Under} \\
    \midrule
    \multicolumn{2}{c}{Across} & \multirow{2}{*}{Down} & \sout{Strike} \\
                            &      &                  & Plain \\
    \bottomrule
\end{tabularx}
"""
        with tempfile.TemporaryDirectory() as tmp:
            tex = Path(tmp) / "in.tex"
            xlsx = Path(tmp) / "out.xlsx"
            tex.write_text(latex, encoding="utf-8")
            tabularx_to_excel(tex, xlsx)
            ws = load_workbook(xlsx).active
            self.assertEqual(ws["A1"].value, "A")
            self.assertTrue(ws["A1"].font.bold)
            self.assertEqual(ws["B1"].font.color.rgb[-6:] if isinstance(ws["B1"].font.color.rgb, str) else ws["B1"].font.color.rgb, "FF0000")
            self.assertEqual(ws["C1"].fill.fgColor.rgb[-6:] if isinstance(ws["C1"].fill.fgColor.rgb, str) else ws["C1"].fill.fgColor.rgb, "00FF00")
            self.assertEqual(ws["D1"].font.underline, "single")
            self.assertIn("A2:B2", {str(r) for r in ws.merged_cells.ranges})
            self.assertIn("C2:C3", {str(r) for r in ws.merged_cells.ranges})
            self.assertEqual(ws["A2"].value, "Across")
            self.assertEqual(ws["D2"].font.strike, True)

    def test_escaped_special_characters(self):
        latex = "\\begin{tabularx}{\\textwidth}{X}\nA \\& B \\% C \\_ D \\\\n\\end{tabularx}"
        with tempfile.TemporaryDirectory() as tmp:
            tex = Path(tmp) / "in.tex"
            xlsx = Path(tmp) / "out.xlsx"
            tex.write_text(latex, encoding="utf-8")
            tabularx_to_excel(tex, xlsx)
            self.assertEqual(load_workbook(xlsx).active["A1"].value, "A & B % C _ D")

if __name__ == "__main__":
    unittest.main()
