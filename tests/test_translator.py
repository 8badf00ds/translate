"""Logic tests for src/translator.py using a deterministic stub engine."""
from __future__ import annotations

import io
import json
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from datetime import date, datetime
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src import translator
from tests.sample_builder import build_demo_workbook

DEMO_TRANSLATIONS = {
    "产品名称": "Product Name",
    "备注说明": "Remarks",
    "中英混杂的 Product 描述": "Mixed Chinese and English product description",
    "第一行中文": "First line in Chinese",
    "第三行 混合 English": "Third line mixed English",
    "重复文本": "Repeated text",
    "合并单元格标题": "Merged cell title",
    "带背景色的标题": "Title with background color",
    "纯中文": "Pure Chinese",
    "Sheet 名称保持不变": "Sheet name remains unchanged",
    "带缩进的中文标题": "Indented Chinese title",
    "合计：1,234.50 元": "Total: 1,234.50 yuan",
    "第二页标题": "Second page title",
}

EXPECTED_UNIQUE_LINES = [
    "产品名称",
    "备注说明",
    "中英混杂的 Product 描述",
    "第一行中文",
    "第三行 混合 English",
    "重复文本",
    "合并单元格标题",
    "带背景色的标题",
    "纯中文",
    "Sheet 名称保持不变",
    "带缩进的中文标题",
    "合计：1,234.50 元",
    "第二页标题",
]


class FakeEngine:
    """Deterministic engine: every input must exist in the dictionary."""

    def __init__(self, dictionary: dict[str, str] | None = None) -> None:
        self.dictionary = dict(dictionary or {})
        self.batches: list[list[str]] = []
        self.calls: list[str] = []

    def translate_batch(self, texts):
        batch = list(texts)
        self.batches.append(batch)
        self.calls.extend(batch)
        results = []
        for text in batch:
            if text not in self.dictionary:
                raise AssertionError(f"Unexpected engine input: {text!r}")
            results.append(self.dictionary[text])
        return results


class CharTokenizer:
    """One character == one token, for testing chunking without a real model."""

    def encode(self, text, out_type=str):
        return list(text)


class TranslatorUnitTests(unittest.TestCase):
    def setUp(self) -> None:
        self._temp = tempfile.TemporaryDirectory()
        self.temp_dir = Path(self._temp.name)

    def tearDown(self) -> None:
        self._temp.cleanup()

    def test_end_to_end_workbook_translation_and_style_preservation(self) -> None:
        source = build_demo_workbook(self.temp_dir / "demo.xlsx")
        output = self.temp_dir / "demo_EN.xlsx"
        engine = FakeEngine(DEMO_TRANSLATIONS)
        progress: list[tuple[int, int]] = []
        scanned = []

        result = translator.process_workbook(
            source,
            engine=engine,
            glossary={},
            batch_size=5,
            progress_callback=lambda done, total: progress.append((done, total)),
            on_scanned=scanned.append,
        )

        self.assertEqual(result.output_path, output.resolve())
        self.assertFalse(result.copied_without_changes)
        self.assertEqual(result.stats.sheets, 3)
        self.assertEqual(result.stats.candidate_cells, 16)
        self.assertEqual(result.stats.unique_lines, 13)
        self.assertEqual(result.stats.translated_lines, 13)
        self.assertEqual(result.stats.translated_cells, 16)
        self.assertEqual(result.stats.formula_cells_skipped, 3)
        self.assertEqual(len(scanned), 1)
        self.assertEqual(scanned[0].unique_lines, 13)

        # Global dedupe + batch=5 -> 3 batches, 13 unique calls.
        self.assertEqual([len(batch) for batch in engine.batches], [5, 5, 3])
        self.assertEqual(progress, [(5, 13), (10, 13), (13, 13)])
        self.assertEqual(engine.calls, EXPECTED_UNIQUE_LINES)
        self.assertEqual(engine.calls.count("重复文本"), 1)

        # Formulas / pure English / numbers / symbols must never reach the engine.
        for forbidden in (
            "=SUM(C2,100)",
            '=IF(C2>0,"有货","缺货")',
            "=SUM(主表!C2,100)",
            "Product Name",
            "Version 2.0",
            "---",
            "Second line keep",
        ):
            self.assertNotIn(forbidden, engine.calls)

        self.assertTrue(output.is_file())

        # Original file must remain untouched.
        original_wb = load_workbook(source)
        self.assertEqual(original_wb["主表"]["A1"].value, "产品名称")
        self.assertEqual(original_wb["主表"]["A3"].value, "第一行中文\nSecond line keep\n第三行 混合 English")
        original_wb.close()

        wb = load_workbook(output)
        ws = wb["主表"]
        ws2 = wb["第二页"]

        # Sheet structure preserved.
        self.assertEqual(wb.sheetnames, ["主表", "第二页", "空表"])

        # Pure Chinese + mixed + pure English untouched.
        self.assertEqual(ws["A1"].value, "Product Name")
        self.assertEqual(ws["B1"].value, "Product Name")
        self.assertEqual(ws["C1"].value, "Remarks")
        self.assertEqual(ws["D1"].value, "Remarks")
        self.assertEqual(ws["A2"].value, "Mixed Chinese and English product description")
        self.assertEqual(ws["B2"].value, "Version 2.0")
        self.assertEqual(ws["C2"].value, 12345)
        self.assertEqual(ws["C3"].value, "---")
        self.assertEqual(ws["D7"].value, "OK")

        # Dates and number formats preserved.
        date_value = ws["D2"].value
        self.assertIsInstance(date_value, (date, datetime))
        self.assertEqual(date_value.date() if isinstance(date_value, datetime) else date_value, date(2026, 12, 14))
        self.assertEqual(ws["D2"].number_format, "yyyy-mm-dd")

        # Multiline: Chinese lines translated, English line untouched, breaks preserved.
        self.assertEqual(
            ws["A3"].value,
            "First line in Chinese\nSecond line keep\nThird line mixed English",
        )

        # Formulas untouched, including a Chinese string literal inside a formula.
        self.assertEqual(ws["B3"].value, "=SUM(C2,100)")
        self.assertEqual(ws["B7"].value, '=IF(C2>0,"有货","缺货")')
        self.assertEqual(ws2["A4"].value, "=SUM(主表!C2,100)")

        # Repeated text translated once and written everywhere.
        self.assertEqual(ws["D3"].value, "Repeated text")
        self.assertEqual(ws["C4"].value, "Repeated text")
        self.assertEqual(ws["D4"].value, "Repeated text")
        self.assertEqual(ws["A6"].value, "Repeated text")
        self.assertEqual(ws2["A1"].value, "Repeated text")

        # Remaining cells.
        self.assertEqual(ws["A4"].value, "Merged cell title")
        self.assertEqual(ws["C5"].value, "Title with background color")
        self.assertEqual(ws["D5"].value, "Pure Chinese")
        self.assertEqual(ws["C6"].value, "Sheet name remains unchanged")
        self.assertEqual(ws["A7"].value, "  Indented Chinese title  ")
        self.assertEqual(ws["C7"].value, "Total: 1,234.50 yuan")
        self.assertEqual(ws2["A2"].value, "Second page title")
        self.assertEqual(ws2["B2"].value, "Notes")
        self.assertEqual(ws2["A3"].value, 42)

        # Merged range and styles preserved.
        self.assertEqual([str(rng) for rng in ws.merged_cells.ranges], ["A4:B5"])
        self.assertIsNone(ws["B4"].value)
        self.assertEqual(ws["A1"].fill.fgColor.rgb, "FFD9EAF7")
        self.assertTrue(ws["A1"].font.bold)
        self.assertEqual(ws["A1"].font.name, "Arial")
        self.assertEqual(ws["A1"].font.color.rgb, "FF1F4E78")
        self.assertEqual(ws["A1"].alignment.horizontal, "center")
        self.assertEqual(ws["A1"].border.left.style, "thin")

        self.assertEqual(ws["A4"].fill.fgColor.rgb, "FFFCE4D6")
        self.assertTrue(ws["A4"].font.bold)
        self.assertEqual(ws["A4"].font.color.rgb, "FFC00000")
        self.assertTrue(ws["A4"].alignment.wrap_text)
        self.assertEqual(ws["A4"].alignment.horizontal, "center")

        self.assertEqual(ws["C5"].fill.fgColor.rgb, "FFE2EFDA")
        self.assertTrue(ws["C5"].font.italic)
        self.assertEqual(ws["C5"].font.color.rgb, "FF375623")
        self.assertEqual(ws["C5"].alignment.vertical, "top")
        self.assertTrue(ws["C5"].alignment.wrap_text)
        self.assertEqual(ws["C5"].border.bottom.style, "thin")
        self.assertEqual(ws["C5"].number_format, "@")

        self.assertEqual(ws["B3"].fill.fgColor.rgb, "FFF2F2F2")
        self.assertTrue(ws["B3"].font.bold)

        self.assertAlmostEqual(ws.column_dimensions["A"].width, 28.0)
        self.assertAlmostEqual(ws.column_dimensions["B"].width, 24.0)
        self.assertAlmostEqual(ws.column_dimensions["C"].width, 20.0)
        self.assertAlmostEqual(ws.column_dimensions["D"].width, 18.0)
        self.assertAlmostEqual(ws2.column_dimensions["A"].width, 22.0)
        self.assertAlmostEqual(ws.row_dimensions[1].height, 24.0)
        self.assertAlmostEqual(ws.row_dimensions[3].height, 45.0)
        self.assertAlmostEqual(ws.row_dimensions[5].height, 30.0)
        wb.close()

    def test_workbook_without_chinese_is_copied_untouched(self) -> None:
        source = self.temp_dir / "english_only.xlsx"
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "Product Name"
        ws["A2"] = 123
        ws["A3"] = "=SUM(A2,1)"
        wb.save(source)
        wb.close()

        class ExplodingEngine:
            def translate_batch(self, texts):
                raise AssertionError("engine should not be called")

        result = translator.process_workbook(source, engine=ExplodingEngine())
        self.assertTrue(result.copied_without_changes)
        self.assertEqual(result.stats.unique_lines, 0)
        self.assertEqual(result.output_path.read_bytes(), source.read_bytes())

    def test_crlf_and_edge_whitespace_are_preserved(self) -> None:
        text = "  第一行  \r\nSecond line\r\n\t第三行\t"
        self.assertEqual(translator.extract_translatable_cores(text), ["第一行", "第三行"])
        rebuilt = translator.rebuild_cell_text(
            text, {"第一行": "First line", "第三行": "Third line"}
        )
        self.assertEqual(rebuilt, "  First line  \r\nSecond line\r\n\tThird line\t")

    def test_glossary_placeholder_restore(self) -> None:
        glossary = {"发票": "invoice", "客户": "customer"}
        engine = FakeEngine(
            {"请发送XQZ0QX给XQZ1QX": "Please send XQZ0QX to XQZ1QX."}
        )
        results = translator.translate_unique_lines(
            ["请发送发票给客户"], engine, glossary=glossary
        )
        self.assertEqual(results, ["Please send invoice to customer."])
        self.assertEqual(engine.calls, ["请发送XQZ0QX给XQZ1QX"])

    def test_glossary_longest_match_wins(self) -> None:
        glossary = {"发票": "invoice", "发票抬头": "invoice title"}
        engine = FakeEngine(
            {"请填写XQZ0QX和XQZ1QX": "Please fill in XQZ0QX and XQZ1QX."}
        )
        results = translator.translate_unique_lines(
            ["请填写发票抬头和发票"], engine, glossary=glossary
        )
        self.assertEqual(results, ["Please fill in invoice title and invoice."])

    def test_glossary_restore_tolerates_case_and_spaces(self) -> None:
        protector = translator.GlossaryProtector({"发票": "invoice", "客户": "customer"})
        mapping = {"XQZ0QX": "invoice", "XQZ1QX": "customer"}
        restored, ok = protector.restore("Please send xqz 0 qx to XQZ1QX.", mapping)
        self.assertTrue(ok)
        self.assertEqual(restored, "Please send invoice to customer.")

        missing, ok = protector.restore("Please send it.", mapping)
        self.assertFalse(ok)
        self.assertEqual(missing, "Please send it.")

    def test_glossary_fallback_when_placeholder_lost(self) -> None:
        glossary = {"发票": "invoice", "客户": "customer"}
        engine = FakeEngine(
            {
                "请发送XQZ0QX给XQZ1QX": "Please send it.",  # placeholders lost
                "请发送": "Please send",
                "给": "to",
            }
        )
        results = translator.translate_unique_lines(
            ["请发送发票给客户"], engine, glossary=glossary
        )
        self.assertEqual(results, ["Please send invoice to customer"])
        self.assertEqual(engine.calls[0], "请发送XQZ0QX给XQZ1QX")
        self.assertEqual(set(engine.calls[1:]), {"请发送", "给"})

    def test_glossary_fallback_when_placeholder_duplicated(self) -> None:
        glossary = {"发票": "invoice", "客户": "customer"}
        engine = FakeEngine(
            {
                "请发送XQZ0QX给XQZ1QX": "Please send XQZ0QX XQZ0QX to XQZ1QX.",
                "请发送": "Please send",
                "给": "to",
            }
        )
        results = translator.translate_unique_lines(
            ["请发送发票给客户"], engine, glossary=glossary
        )
        self.assertEqual(results, ["Please send invoice to customer"])

    def test_glossary_with_english_proper_nouns(self) -> None:
        glossary = {"ACME": "ACME Corporation", "API": "Application Programming Interface"}
        engine = FakeEngine(
            {"请调用XQZ0QX的XQZ1QX": "Please call the XQZ0QX XQZ1QX."}
        )
        results = translator.translate_unique_lines(
            ["请调用ACME的API"], engine, glossary=glossary
        )
        self.assertEqual(
            results, ["Please call the ACME Corporation Application Programming Interface."]
        )

    def test_load_glossary(self) -> None:
        self.assertEqual(translator.load_glossary(self.temp_dir / "missing.json"), {})

        valid = self.temp_dir / "glossary.json"
        valid.write_text('{"发票": "invoice", " 客户 ": " customer "}', encoding="utf-8-sig")
        self.assertEqual(translator.load_glossary(valid), {"发票": "invoice", "客户": "customer"})

        broken = self.temp_dir / "broken.json"
        broken.write_text("{not valid json", encoding="utf-8")
        with self.assertRaises(translator.GlossaryError):
            translator.load_glossary(broken)

        not_object = self.temp_dir / "list.json"
        not_object.write_text('["发票", "invoice"]', encoding="utf-8")
        with self.assertRaises(translator.GlossaryError):
            translator.load_glossary(not_object)

        bad_value = self.temp_dir / "bad_value.json"
        bad_value.write_text('{"发票": 123}', encoding="utf-8")
        with self.assertRaises(translator.GlossaryError):
            translator.load_glossary(bad_value)

    def test_parse_dragged_paths_for_windows_console(self) -> None:
        raw = '"C:\\Users\\A B\\报告.xlsx" "D:\\data\\x.xlsx"'
        self.assertEqual(
            translator.parse_dragged_paths(raw, windows=True),
            ["C:\\Users\\A B\\报告.xlsx", "D:\\data\\x.xlsx"],
        )
        self.assertEqual(
            translator.parse_dragged_paths("'C:\\tmp\\a.xlsx'", windows=True),
            ["C:\\tmp\\a.xlsx"],
        )
        self.assertEqual(translator.parse_dragged_paths("   ", windows=True), [])

    def test_validate_input_files(self) -> None:
        good = self.temp_dir / "a.xlsx"
        good.write_bytes(b"placeholder")
        upper = self.temp_dir / "b.XLSX"
        upper.write_bytes(b"placeholder")
        text_file = self.temp_dir / "note.txt"
        text_file.write_text("x", encoding="utf-8")
        lock_file = self.temp_dir / "~$a.xlsx"
        lock_file.write_bytes(b"x")

        valid, invalid = translator.validate_input_files(
            [str(good), str(good), str(upper), str(text_file), str(lock_file), str(self.temp_dir / "missing.xlsx")]
        )
        self.assertEqual(valid, [good.resolve(), upper.resolve()])
        reasons = {name: reason for name, reason in invalid}
        self.assertIn("仅支持 .xlsx", reasons[str(text_file)])
        self.assertIn("临时锁文件", reasons[str(lock_file)])
        self.assertIn("文件不存在", reasons[str(self.temp_dir / "missing.xlsx")])

    def test_default_thread_settings(self) -> None:
        self.assertEqual(translator.default_thread_settings(1), (1, 1))
        self.assertEqual(translator.default_thread_settings(4), (4, 1))
        self.assertEqual(translator.default_thread_settings(8), (8, 1))
        self.assertEqual(translator.default_thread_settings(12), (6, 2))
        self.assertEqual(translator.default_thread_settings(16), (8, 2))
        self.assertEqual(translator.default_thread_settings(32), (8, 2))
        intra, inter = translator.default_thread_settings()
        self.assertGreaterEqual(intra, 1)
        self.assertGreaterEqual(inter, 1)

    def test_output_path_and_frozen_paths(self) -> None:
        self.assertEqual(
            translator.output_path_for("/tmp/报告.xlsx"), Path("/tmp/报告_EN.xlsx")
        )
        fake_exe = self.temp_dir / "ExcelTranslator.exe"
        with mock.patch.object(sys, "frozen", True, create=True), mock.patch.object(
            sys, "executable", str(fake_exe)
        ):
            self.assertEqual(translator.get_app_dir(), fake_exe.resolve().parent)
            self.assertEqual(
                translator.default_model_dir(), fake_exe.resolve().parent / "models" / "zh-en"
            )
            self.assertEqual(
                translator.default_glossary_path(), fake_exe.resolve().parent / "glossary.json"
            )
        self.assertEqual(translator.get_app_dir(), ROOT)

    def test_validate_model_dir_reports_missing_files(self) -> None:
        with self.assertRaises(translator.ModelNotFoundError) as ctx:
            translator.validate_model_dir(self.temp_dir / "no-model")
        self.assertIn("model.bin", str(ctx.exception))

    def test_split_long_text_and_keep_ascii_tokens_intact(self) -> None:
        tokenizer = CharTokenizer()
        text = "你好。世界！" + "啊" * 50
        chunks = translator.split_long_text(text, tokenizer, max_tokens=20)
        self.assertGreater(len(chunks), 1)
        self.assertEqual("".join(chunks), text)
        for chunk in chunks:
            self.assertLessEqual(len(tokenizer.encode(chunk)) + 1, 20)

        text_with_token = "中" * 15 + "XQZ0QX" + "文" * 15
        chunks2 = translator.split_long_text(text_with_token, tokenizer, max_tokens=20)
        self.assertEqual("".join(chunks2), text_with_token)
        self.assertTrue(any("XQZ0QX" in chunk for chunk in chunks2))

    def test_console_progress_non_tty(self) -> None:
        buffer = io.StringIO()
        progress = translator.ConsoleProgress(stream=buffer, width=10)
        progress.update(0, 2)
        progress.update(1, 2)
        progress.update(2, 2)
        progress.finish()
        lines = buffer.getvalue().splitlines()
        self.assertEqual(len(lines), 3)
        self.assertIn("[----------] 0/2 (  0.0%)", lines[0])
        self.assertIn("[#####-----] 1/2 ( 50.0%)", lines[1])
        self.assertIn("[##########] 2/2 (100.0%)", lines[2])

    def test_runtime_module_does_not_import_torch_or_transformers(self) -> None:
        code = (
            "import sys; import src.translator; "
            "assert 'torch' not in sys.modules, 'torch imported at runtime'; "
            "assert 'transformers' not in sys.modules, 'transformers imported at runtime'; "
            "print('ok')"
        )
        completed = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(completed.returncode, 0, msg=completed.stderr)
        self.assertEqual(completed.stdout.strip(), "ok")

    def test_cli_no_pause_reports_missing_model(self) -> None:
        source = self.temp_dir / "cli.xlsx"
        wb = Workbook()
        wb.active["A1"] = "产品名称"
        wb.save(source)
        wb.close()
        buffer = io.StringIO()
        with redirect_stdout(buffer):
            code = translator.main(
                [
                    "--no-pause",
                    "--model-dir",
                    str(self.temp_dir / "missing-model"),
                    "--glossary",
                    str(self.temp_dir / "no-glossary.json"),
                    str(source),
                ]
            )
        self.assertEqual(code, 1)
        output = buffer.getvalue()
        self.assertIn("找不到模型文件", output)

    def test_cli_end_to_end_with_stub_engine(self) -> None:
        source = build_demo_workbook(self.temp_dir / "cli_demo.xlsx")
        glossary_file = self.temp_dir / "glossary.json"
        glossary_file.write_text("{}", encoding="utf-8")

        class FakeEngineCtor(FakeEngine):
            def __init__(self, model_dir, **kwargs):
                super().__init__(DEMO_TRANSLATIONS)
                self.model_dir = model_dir
                self.intra_threads = kwargs.get("intra_threads") or 4
                self.inter_threads = kwargs.get("inter_threads") or 1
                self.init_kwargs = kwargs

        buffer = io.StringIO()
        with mock.patch.object(translator, "CTranslate2Engine", FakeEngineCtor):
            with redirect_stdout(buffer):
                code = translator.main(
                    [
                        "--no-pause",
                        "--no-default-glossary",
                        "--no-literal-protection",
                        "--glossary",
                        str(glossary_file),
                        "--batch-size",
                        "4",
                        str(source),
                    ]
                )
        self.assertEqual(code, 0)
        output = buffer.getvalue()
        self.assertIn("cli_demo.xlsx", output)
        self.assertIn("去重后待翻译条目 13 条", output)
        self.assertIn("翻译进度:", output)
        self.assertIn("cli_demo_EN.xlsx", output)
        self.assertIn("处理完成: 成功 1 个，失败 0 个", output)
        self.assertTrue((self.temp_dir / "cli_demo_EN.xlsx").is_file())

    def test_literal_protection_restores_phone_date_and_currency(self) -> None:
        class EchoEngine:
            def __init__(self) -> None:
                self.calls: list[str] = []

            def translate_batch(self, texts):
                batch = list(texts)
                self.calls.extend(batch)
                return ["EN " + text for text in batch]

        line = "请在 2026年12月31日 前支付 1,234.50 元，电话 138-0000-0000。"
        engine = EchoEngine()
        results = translator.translate_unique_lines(
            [line], engine, literal_rules=translator.DEFAULT_LITERAL_RULES
        )
        output = results[0]
        self.assertIn("2026-12-31", output)
        self.assertIn("CNY 1,234.50", output)
        self.assertIn("138-0000-0000", output)
        self.assertNotIn("2026年12月31日", engine.calls[0])
        self.assertNotIn("1,234.50 元", engine.calls[0])
        self.assertNotIn("138-0000-0000", engine.calls[0])
        self.assertIn("XQZ0QX", engine.calls[0])

    def test_load_effective_glossary_merges_defaults_and_user(self) -> None:
        user_file = self.temp_dir / "glossary.json"
        user_file.write_text('{"负责人":"Manager","自定义":"Custom"}', encoding="utf-8")

        merged = translator.load_effective_glossary(
            user_file, defaults_path=self.temp_dir / "missing-defaults.json"
        )
        self.assertEqual(merged["负责人"], "Manager")
        self.assertEqual(merged["产品名称"], "Product Name")
        self.assertEqual(merged["自定义"], "Custom")

        user_only = translator.load_effective_glossary(user_file, include_defaults=False)
        self.assertEqual(user_only, {"负责人": "Manager", "自定义": "Custom"})

    def _build_suggestion_workbook(self, path: Path) -> None:
        wb = Workbook()
        ws = wb.active
        texts = ["产品名称"] * 5 + ["客户名称"] * 4 + ["这是一个句子"]
        for row, text in enumerate(texts, 1):
            ws.cell(row=row, column=1, value=text)
        wb.save(path)
        wb.close()

    def test_suggest_glossary_terms_from_workbook(self) -> None:
        source = self.temp_dir / "suggest.xlsx"
        self._build_suggestion_workbook(source)

        suggestions = translator.suggest_glossary_terms([source], min_count=3, top=20)
        self.assertIn("产品名称", suggestions)
        self.assertIn("客户名称", suggestions)
        self.assertTrue(all(value == "" for value in suggestions.values()))

        filtered = translator.suggest_glossary_terms(
            [source], min_count=3, top=20, existing={"产品名称": "Product Name"}
        )
        self.assertNotIn("产品名称", filtered)

    def test_cli_suggest_glossary(self) -> None:
        source = self.temp_dir / "suggest.xlsx"
        self._build_suggestion_workbook(source)
        output = self.temp_dir / "suggestions.json"

        buffer = io.StringIO()
        with redirect_stdout(buffer):
            code = translator.main(
                [
                    "--no-pause",
                    "--suggest-glossary",
                    "--no-default-glossary",
                    "--suggest-min-count",
                    "2",
                    "--suggest-output",
                    str(output),
                    "--glossary",
                    str(self.temp_dir / "missing.json"),
                    str(source),
                ]
            )
        self.assertEqual(code, 0)
        suggestions = json.loads(output.read_text(encoding="utf-8"))
        self.assertIn("产品名称", suggestions)
        self.assertNotIn("正在加载翻译模型", buffer.getvalue())

    def test_phrase_table_bypasses_engine_and_handles_punctuation(self) -> None:
        engine = FakeEngine(
            {"回归测试通过，不影响主流程": "Return test passed without prejudice to the main process"}
        )
        results = translator.translate_unique_lines(
            ["不影响", "不影响。", "测试用例：", "回归测试通过，不影响主流程"],
            engine,
            glossary={},
            phrases=translator.DEFAULT_PHRASES,
        )
        self.assertEqual(results[0], "No impact")
        self.assertEqual(results[1], "No impact.")
        self.assertEqual(results[2], "Test Case:")
        self.assertEqual(
            results[3], "Regression test passed with no impact on the main process"
        )
        self.assertEqual(engine.calls, ["回归测试通过，不影响主流程"])

    def test_post_edit_rules_fix_known_mistranslations(self) -> None:
        self.assertEqual(
            translator.apply_post_edits("不影响正常使用", "Without prejudice to normal use"),
            "With no impact on normal use",
        )
        self.assertEqual(
            translator.apply_post_edits(
                "提现手续费为0.1%", "Payment of 0.1 per cent of fees"
            ),
            "Withdrawal fee is 0.1%",
        )
        self.assertEqual(
            translator.apply_post_edits("该问题无法复现", "The problem cannot be repeated."),
            "The problem cannot be reproduced.",
        )
        self.assertEqual(
            translator.apply_post_edits("弱网测试通过，无闪退和卡顿", "Weakness test passed, no flashback and Carton."),
            "Weak network test passed, no crash and lag.",
        )


if __name__ == "__main__":
    unittest.main()
