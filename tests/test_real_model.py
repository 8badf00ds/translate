"""Smoke tests against the real converted OPUS-MT model (skipped if not built)."""
from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, PatternFill, Side

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src import translator

MODEL_DIR = Path(os.environ.get("EXCEL_TRANSLATOR_MODEL_DIR", str(ROOT / "models" / "zh-en")))
MODEL_READY = all((MODEL_DIR / name).is_file() for name in translator.REQUIRED_MODEL_FILES)
HAS_CHINESE = translator.CHINESE_RE.search


@unittest.skipUnless(MODEL_READY, f"real model not found at {MODEL_DIR}")
class RealModelTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.engine = translator.CTranslate2Engine(MODEL_DIR, batch_size=8, beam_size=4)

    def setUp(self) -> None:
        self._temp = tempfile.TemporaryDirectory()
        self.temp_dir = Path(self._temp.name)

    def tearDown(self) -> None:
        self._temp.cleanup()

    def _build_workbook(self, path: Path) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"] = "产品名称"
        ws["B1"] = "Product Name"
        ws["A2"] = "欢迎使用星河智算平台"
        ws["A3"] = "请更新 Product Name 并确认 123 个条目。"
        ws["A4"] = "第一行中文\nSecond line keep\n第三行 混合 English"
        ws["A5"] = "合并单元格标题"
        ws.merge_cells("A5:B5")
        ws["C5"] = "=SUM(D5,100)"
        ws["D5"] = 123
        ws["A6"] = "重复文本"
        ws["B6"] = "重复文本"
        ws["C6"] = "重复文本"
        ws["D6"] = "备注"

        ws["A1"].fill = PatternFill("solid", fgColor="FFD9EAF7")
        ws["A1"].font = Font(name="Arial", bold=True, color="FF1F4E78")
        ws["A1"].border = Border(left=Side(style="thin", color="FF4472C4"))
        ws["A5"].fill = PatternFill("solid", fgColor="FFFCE4D6")
        ws["A5"].font = Font(bold=True, color="FFC00000")
        ws.column_dimensions["A"].width = 32
        ws.column_dimensions["B"].width = 20
        ws.row_dimensions[1].height = 24
        wb.save(path)
        wb.close()

    def test_real_model_translates_workbook_with_glossary_and_styles(self) -> None:
        source = self.temp_dir / "real_demo.xlsx"
        self._build_workbook(source)
        glossary = {"星河智算": "Galaxy Compute", "备注": "Notes"}

        result = translator.process_workbook(
            source,
            engine=self.engine,
            glossary=glossary,
            batch_size=8,
        )

        self.assertFalse(result.copied_without_changes)
        self.assertEqual(result.stats.candidate_cells, 9)
        self.assertEqual(result.stats.unique_lines, 8)
        self.assertEqual(result.stats.translated_cells, 9)
        self.assertEqual(result.stats.formula_cells_skipped, 1)
        self.assertTrue(result.output_path.is_file())

        wb = load_workbook(result.output_path)
        ws = wb["Data"]

        a1 = ws["A1"].value
        self.assertTrue(a1 and not HAS_CHINESE(a1))
        self.assertIn("product", a1.lower())
        self.assertEqual(ws["B1"].value, "Product Name")

        a2 = ws["A2"].value
        self.assertTrue(a2 and not HAS_CHINESE(a2))
        self.assertIn("Galaxy Compute", a2)

        a3 = ws["A3"].value
        self.assertTrue(a3 and not HAS_CHINESE(a3))

        lines = ws["A4"].value.split("\n")
        self.assertEqual(len(lines), 3)
        self.assertEqual(lines[1], "Second line keep")
        self.assertTrue(lines[0] and not HAS_CHINESE(lines[0]))
        self.assertTrue(lines[2] and not HAS_CHINESE(lines[2]))

        a5 = ws["A5"].value
        self.assertTrue(a5 and not HAS_CHINESE(a5))
        self.assertEqual([str(rng) for rng in ws.merged_cells.ranges], ["A5:B5"])
        self.assertIsNone(ws["B5"].value)
        self.assertEqual(ws["A5"].fill.fgColor.rgb, "FFFCE4D6")
        self.assertTrue(ws["A5"].font.bold)

        self.assertEqual(ws["C5"].value, "=SUM(D5,100)")
        self.assertEqual(ws["D5"].value, 123)
        self.assertEqual(ws["D6"].value, "Notes")

        repeated = [ws["A6"].value, ws["B6"].value, ws["C6"].value]
        self.assertEqual(len(set(repeated)), 1)
        self.assertTrue(repeated[0] and not HAS_CHINESE(repeated[0]))

        self.assertEqual(ws["A1"].fill.fgColor.rgb, "FFD9EAF7")
        self.assertTrue(ws["A1"].font.bold)
        self.assertEqual(ws["A1"].border.left.style, "thin")
        self.assertAlmostEqual(ws.column_dimensions["A"].width, 32.0)
        self.assertAlmostEqual(ws.column_dimensions["B"].width, 20.0)
        self.assertAlmostEqual(ws.row_dimensions[1].height, 24.0)
        wb.close()

    def test_real_model_glossary_terms_are_exact(self) -> None:
        lines = [
            "欢迎使用星河智算平台",
            "请把发票抬头发送给客户",
            "本季度销售额同比增长 25%，主要来自华东大区。",
        ]
        glossary = {"星河智算": "Galaxy Compute", "发票抬头": "Invoice Title"}
        results = translator.translate_unique_lines(
            lines, self.engine, glossary=glossary, batch_size=8
        )
        self.assertEqual(len(results), 3)
        for line in results:
            self.assertTrue(line.strip())
            self.assertIsNone(HAS_CHINESE(line), msg=f"Chinese left in output: {line!r}")
        self.assertIn("Galaxy Compute", results[0])
        self.assertIn("Invoice Title", results[1])

    def test_real_model_literal_protection_and_default_terms(self) -> None:
        glossary = dict(translator.DEFAULT_GLOSSARY)
        glossary.update({"张三": "Zhang San", "李四": "Li Si"})
        lines = [
            "备注：请联系张三，电话：138-0000-0000，合同金额 1,234.50 元。",
            "请在 2026年12月31日 前完成交付。",
            "负责人：李四；状态：进行中。",
        ]
        results = translator.translate_unique_lines(
            lines,
            self.engine,
            glossary=glossary,
            literal_rules=translator.DEFAULT_LITERAL_RULES,
            batch_size=8,
        )
        self.assertEqual(len(results), 3)
        for result in results:
            self.assertTrue(result.strip())
            self.assertIsNone(HAS_CHINESE(result), msg=result)

        self.assertIn("138-0000-0000", results[0])
        self.assertIn("CNY 1,234.50", results[0])
        self.assertIn("Zhang San", results[0])
        self.assertIn("Remarks", results[0])
        self.assertIn("Contract Amount", results[0])
        self.assertIn("2026-12-31", results[1])
        self.assertIn("Owner", results[2])
        self.assertIn("Li Si", results[2])
        self.assertIn("Status", results[2])
        self.assertIn("In Progress", results[2])

    def test_real_model_handles_overlong_single_line(self) -> None:
        long_line = "本季度销售额同比增长百分之二十五，主要来自华东大区。" * 30
        results = self.engine.translate_batch([long_line])
        self.assertEqual(len(results), 1)
        self.assertTrue(results[0].strip())
        self.assertIsNone(HAS_CHINESE(results[0]), msg=results[0][:300])
        self.assertLess(len(results[0]), 6000)


if __name__ == "__main__":
    unittest.main()
