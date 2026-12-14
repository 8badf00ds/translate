#!/usr/bin/env python3
"""Offline Chinese -> English translator for .xlsx workbooks.

Runtime dependencies: ctranslate2, sentencepiece, openpyxl.
No torch / transformers import is allowed in this module.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shlex
import shutil
import sys
import tempfile
import time
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Any, Callable, Iterable, Mapping, Protocol, Sequence

import ctranslate2
import sentencepiece as spm
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell

APP_NAME = "ExcelTranslator"
MODEL_DIR_RELATIVE = Path("models") / "zh-en"
DEFAULT_GLOSSARY_NAME = "glossary.json"
REQUIRED_MODEL_FILES = ("model.bin", "config.json", "source.spm", "target.spm")
MODEL_DATA_FILES = (
    "model.bin",
    "config.json",
    "shared_vocabulary.json",
    "source_vocabulary.txt",
    "target_vocabulary.txt",
    "vocabulary.json",
    "vocabulary.txt",
)

DEFAULT_BATCH_SIZE = 32
DEFAULT_BEAM_SIZE = 4
DEFAULT_MAX_SOURCE_TOKENS = 480
EOS_TOKEN = "</s>"

CHINESE_RE = re.compile(r"[\u4e00-\u9fff]")
LINE_BREAK_RE = re.compile(r"(\r\n|\n|\r)")
EDGE_WS_RE = re.compile(r"^(\s*)(.*?)(\s*)$", re.DOTALL)
PRIMARY_BREAK_RE = re.compile(r"[^。！？!?；;]+[。！？!?；;]*|[。！？!?；;]+")
SECONDARY_BREAK_RE = re.compile(r"[^，,、：:]+[，,、：:]*|[，,、：:]+")

_CJK_PUNCT_TRANS = str.maketrans(
    {
        "（": "(",
        "）": ")",
        "【": "[",
        "】": "]",
        "，": ",",
        "。": ".",
        "；": ";",
        "：": ":",
        "！": "!",
        "？": "?",
        "、": ",",
        "“": '"',
        "”": '"',
        "‘": "'",
        "’": "'",
    }
)

ProgressCallback = Callable[[int, int], None]
ScannedCallback = Callable[["WorkbookStats"], None]


class TranslatorError(Exception):
    """Base exception for expected, user-facing errors."""


class ModelNotFoundError(TranslatorError):
    """Raised when the CTranslate2 model directory is missing required files."""


class GlossaryError(TranslatorError):
    """Raised when glossary.json exists but cannot be parsed or validated."""


class TranslationEngine(Protocol):
    """Minimal engine interface so the Excel layer can be tested with a stub."""

    def translate_batch(self, texts: Sequence[str]) -> list[str]:
        ...


# ---------------------------------------------------------------------------
# Paths, threads and model validation
# ---------------------------------------------------------------------------


def get_app_dir() -> Path:
    """Directory that contains the exe (frozen) or the repository root (source)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def default_model_dir() -> Path:
    return get_app_dir() / MODEL_DIR_RELATIVE


def default_glossary_path() -> Path:
    return get_app_dir() / DEFAULT_GLOSSARY_NAME


def output_path_for(input_path: Path | str) -> Path:
    path = Path(input_path)
    return path.with_name(f"{path.stem}_EN.xlsx")


def validate_model_dir(model_dir: Path | str) -> Path:
    path = Path(model_dir)
    missing = [name for name in REQUIRED_MODEL_FILES if not (path / name).is_file()]
    if missing:
        raise ModelNotFoundError(
            f"找不到模型文件: {path}（缺少 {', '.join(missing)}）。\n"
            "请确认 models/zh-en 文件夹与程序位于同一目录，或使用 --model-dir 指定模型目录。"
        )
    return path


def default_thread_settings(cpu_count: int | None = None) -> tuple[int, int]:
    """Return (intra_threads, inter_threads) sized to the available CPU cores."""
    cpus = max(1, int(cpu_count or os.cpu_count() or 4))
    if cpus >= 12:
        inter_threads = 2
        intra_threads = max(1, min(8, cpus // inter_threads))
    else:
        inter_threads = 1
        intra_threads = max(1, min(8, cpus))
    return intra_threads, inter_threads


# ---------------------------------------------------------------------------
# Glossary loading and placeholder protection
# ---------------------------------------------------------------------------


def load_glossary(path: Path | str | None) -> dict[str, str]:
    """Load an optional glossary JSON file. Missing file -> empty dict."""
    if path is None:
        return {}
    glossary_path = Path(path)
    if not glossary_path.is_file():
        return {}
    try:
        raw = glossary_path.read_text(encoding="utf-8-sig")
    except OSError as exc:
        raise GlossaryError(f"无法读取术语表 {glossary_path}: {exc}") from exc
    except UnicodeDecodeError as exc:
        raise GlossaryError(f"术语表 {glossary_path} 不是有效的 UTF-8 编码文本。") from exc
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise GlossaryError(
            f"术语表 JSON 解析失败（第 {exc.lineno} 行第 {exc.colno} 列）: {exc.msg}"
        ) from exc
    if not isinstance(data, dict):
        raise GlossaryError('术语表必须是 JSON 对象，格式如 {"中文词": "English"}。')
    result: dict[str, str] = {}
    for key, value in data.items():
        if not isinstance(key, str) or not isinstance(value, str):
            raise GlossaryError("术语表的键和值都必须是字符串。")
        clean_key = key.strip()
        if not clean_key:
            continue
        result[clean_key] = value.strip()
    return result


def normalize_english_spacing(text: str) -> str:
    """Collapse whitespace and remove spaces that NMT may add around punctuation."""
    text = re.sub(r"\s+", " ", text).strip()
    text = re.sub(r"\s+([,.;:!?%)\]）】])", r"\1", text)
    text = re.sub(r"([(\[（【])\s+", r"\1", text)
    return text


@lru_cache(maxsize=512)
def _placeholder_pattern(token: str) -> re.Pattern[str]:
    # Tolerate spaces / hyphens / underscores inserted between characters, and case changes.
    body = r"[\s\-_]*".join(re.escape(char) for char in token)
    return re.compile(body, re.IGNORECASE)


class GlossaryProtector:
    """Replace glossary terms with NMT-friendly ASCII placeholders and restore them.

    If the model drops, duplicates or mangles a placeholder, ``restore`` reports
    failure and the caller falls back to translating around fixed glossary terms.
    """

    def __init__(self, glossary: Mapping[str, str] | None) -> None:
        self.glossary: dict[str, str] = {}
        if glossary:
            for key, value in glossary.items():
                if isinstance(key, str) and key.strip() and isinstance(value, str):
                    self.glossary[key.strip()] = value.strip()
        self._keys = sorted(self.glossary, key=len, reverse=True)
        self._pattern = (
            re.compile("|".join(re.escape(key) for key in self._keys))
            if self._keys
            else None
        )

    @property
    def enabled(self) -> bool:
        return self._pattern is not None

    def protect(self, text: str) -> tuple[str, dict[str, str]]:
        if not self._pattern:
            return text, {}
        matches = list(self._pattern.finditer(text))
        if not matches:
            return text, {}
        prefix = "XQZ"
        while any(f"{prefix}{index}QX" in text for index in range(len(matches))):
            prefix += "X"
        pieces: list[str] = []
        mapping: dict[str, str] = {}
        last = 0
        for index, match in enumerate(matches):
            pieces.append(text[last:match.start()])
            token = f"{prefix}{index}QX"
            mapping[token] = self.glossary[match.group(0)]
            pieces.append(token)
            last = match.end()
        pieces.append(text[last:])
        return "".join(pieces), mapping

    def restore(self, translated: str, mapping: Mapping[str, str]) -> tuple[str, bool]:
        if not mapping:
            return translated, True
        result = translated
        for token, value in mapping.items():
            matches = list(_placeholder_pattern(token).finditer(result))
            if len(matches) != 1:
                return translated, False
            match = matches[0]
            # Pad with spaces so adjacent glossary terms / English words do not stick together.
            result = result[: match.start()] + f" {value} " + result[match.end() :]
        return normalize_english_spacing(result), True

    def segment(self, text: str) -> list[tuple[str, str]]:
        """Split text into ('term', english) and ('text', untouched fragment) parts."""
        if not self._pattern:
            return [("text", text)]
        parts: list[tuple[str, str]] = []
        last = 0
        for match in self._pattern.finditer(text):
            if match.start() > last:
                parts.append(("text", text[last : match.start()]))
            parts.append(("term", self.glossary[match.group(0)]))
            last = match.end()
        if last < len(text):
            parts.append(("text", text[last:]))
        return parts


def _needs_space(previous: str, following: str) -> bool:
    if not previous or not following:
        return False
    if following in ",.;:!?%)]}\"'":
        return False
    if previous in "([{\"'":
        return False
    return True


def _join_fallback_pieces(pieces: Sequence[str]) -> str:
    result = ""
    for piece in pieces:
        piece = piece.strip()
        if not piece:
            continue
        if result and _needs_space(result[-1], piece[0]):
            result += " "
        result += piece
    return normalize_english_spacing(result)


# ---------------------------------------------------------------------------
# CTranslate2 engine
# ---------------------------------------------------------------------------


def _is_ascii_word_char(char: str) -> bool:
    return bool(char) and char.isascii() and (char.isalnum() or char == "_")


def _fits_source_limit(sp_source: Any, text: str, max_tokens: int) -> bool:
    # Reserve one token for the EOS marker required by Marian / OPUS-MT.
    return len(sp_source.encode(text, out_type=str)) + 1 <= max_tokens


def _hard_split_by_tokens(sp_source: Any, text: str, max_tokens: int) -> list[str]:
    pieces: list[str] = []
    length = len(text)
    start = 0
    while start < length:
        low, high = start + 1, length
        best = start + 1
        while low <= high:
            middle = (low + high) // 2
            if _fits_source_limit(sp_source, text[start:middle], max_tokens):
                best = middle
                low = middle + 1
            else:
                high = middle - 1
        # Avoid cutting through an ASCII word or a glossary placeholder such as XQZ0QX.
        if (
            best < length
            and _is_ascii_word_char(text[best - 1])
            and _is_ascii_word_char(text[best])
        ):
            back = best
            while back > start and _is_ascii_word_char(text[back - 1]):
                back -= 1
            if back > start:
                best = back
        pieces.append(text[start:best])
        start = best
    return pieces


def split_long_text(
    text: str,
    sp_source: Any,
    max_tokens: int = DEFAULT_MAX_SOURCE_TOKENS,
) -> list[str]:
    """Split an over-long single line at sentence/clause boundaries, then by tokens."""
    if not text or _fits_source_limit(sp_source, text, max_tokens):
        return [text]

    pieces: list[str] = []
    for sentence in PRIMARY_BREAK_RE.findall(text):
        if not sentence:
            continue
        if _fits_source_limit(sp_source, sentence, max_tokens):
            pieces.append(sentence)
            continue
        for clause in SECONDARY_BREAK_RE.findall(sentence):
            if not clause:
                continue
            if _fits_source_limit(sp_source, clause, max_tokens):
                pieces.append(clause)
            else:
                pieces.extend(_hard_split_by_tokens(sp_source, clause, max_tokens))
    if not pieces:
        pieces = _hard_split_by_tokens(sp_source, text, max_tokens)

    chunks: list[str] = []
    current = ""
    for piece in pieces:
        candidate = current + piece
        if current and not _fits_source_limit(sp_source, candidate, max_tokens):
            chunks.append(current)
            current = piece
        else:
            current = candidate
    if current:
        chunks.append(current)
    return chunks or [text]


class CTranslate2Engine:
    """CPU int8 translator backed by a converted OPUS-MT model."""

    def __init__(
        self,
        model_dir: Path | str,
        *,
        intra_threads: int | None = None,
        inter_threads: int | None = None,
        beam_size: int = DEFAULT_BEAM_SIZE,
        batch_size: int = DEFAULT_BATCH_SIZE,
        max_source_tokens: int = DEFAULT_MAX_SOURCE_TOKENS,
    ) -> None:
        self.model_dir = validate_model_dir(model_dir)
        auto_intra, auto_inter = default_thread_settings()
        self.intra_threads = max(1, int(intra_threads)) if intra_threads else auto_intra
        self.inter_threads = max(1, int(inter_threads)) if inter_threads else auto_inter
        self.beam_size = max(1, int(beam_size))
        self.batch_size = max(1, int(batch_size))
        if max_source_tokens < 16:
            raise ValueError("max_source_tokens 必须 >= 16")
        self.max_source_tokens = max_source_tokens

        try:
            # Load model files in Python and pass them in memory. CTranslate2 and
            # SentencePiece then never open the path themselves, which avoids
            # Windows non-ASCII path issues (e.g. C:\Users\张三\Desktop\...).
            source_spm = (self.model_dir / "source.spm").read_bytes()
            target_spm = (self.model_dir / "target.spm").read_bytes()
            model_files: dict[str, bytes] = {}
            for name in MODEL_DATA_FILES:
                path = self.model_dir / name
                if path.is_file():
                    model_files[name] = path.read_bytes()

            self._source_sp = spm.SentencePieceProcessor(model_proto=source_spm)
            self._target_sp = spm.SentencePieceProcessor(model_proto=target_spm)
            self._translator = ctranslate2.Translator(
                "exceltranslator-model",
                device="cpu",
                compute_type="int8",
                intra_threads=self.intra_threads,
                inter_threads=self.inter_threads,
                files=model_files,
            )
        except Exception as exc:  # pragma: no cover - depends on broken model files
            raise TranslatorError(f"加载翻译模型失败: {exc}") from exc

    def _decode_result(self, source_chunk: str, result: Any) -> str:
        hypotheses = getattr(result, "hypotheses", None) or []
        tokens = hypotheses[0] if hypotheses else []
        clean_tokens = [token for token in tokens if token not in {"</s>", "<pad>", "<unk>"}]
        text = self._target_sp.decode(clean_tokens).strip()
        text = re.sub(r"[ \t]+", " ", text)
        return text or source_chunk.strip()

    def translate_batch(self, texts: Sequence[str]) -> list[str]:
        if not texts:
            return []

        chunk_groups: list[list[str]] = []
        flat_chunks: list[str] = []
        for text in texts:
            if not text:
                chunk_groups.append([])
                continue
            chunks = split_long_text(text, self._source_sp, self.max_source_tokens)
            chunk_groups.append(chunks)
            flat_chunks.extend(chunks)

        if not flat_chunks:
            return ["" for _ in texts]

        token_batches: list[list[str]] = []
        for chunk in flat_chunks:
            tokens = self._source_sp.encode(chunk, out_type=str)
            tokens.append(EOS_TOKEN)  # Required: converted config has add_source_eos=false.
            token_batches.append(tokens)

        results = self._translator.translate_batch(
            token_batches,
            beam_size=self.beam_size,
            max_batch_size=self.batch_size,
            max_decoding_length=512,
        )
        translated_chunks = [
            self._decode_result(chunk, result)
            for chunk, result in zip(flat_chunks, results)
        ]

        output: list[str] = []
        offset = 0
        for chunks in chunk_groups:
            if not chunks:
                output.append("")
                continue
            group = translated_chunks[offset : offset + len(chunks)]
            offset += len(chunks)
            joined = " ".join(part for part in (item.strip() for item in group) if part)
            output.append(joined.strip())
        return output


# ---------------------------------------------------------------------------
# Translation pipeline with dedupe, glossary and progress
# ---------------------------------------------------------------------------


def _run_batches(
    engine: TranslationEngine,
    texts: Sequence[str],
    batch_size: int,
    progress_callback: ProgressCallback | None = None,
) -> list[str]:
    outputs: list[str] = []
    total = len(texts)
    for start in range(0, total, batch_size):
        batch = list(texts[start : start + batch_size])
        translated = list(engine.translate_batch(batch))
        if len(translated) != len(batch):
            raise TranslatorError(
                f"翻译引擎返回数量不匹配: 输入 {len(batch)} 条，返回 {len(translated)} 条。"
            )
        outputs.extend(translated)
        if progress_callback is not None:
            progress_callback(min(start + batch_size, total), total)
    return outputs


def translate_unique_lines(
    lines: Sequence[str],
    engine: TranslationEngine,
    *,
    glossary: Mapping[str, str] | None = None,
    batch_size: int = DEFAULT_BATCH_SIZE,
    progress_callback: ProgressCallback | None = None,
) -> list[str]:
    """Translate unique line strings in batches, protecting glossary terms."""
    lines = list(lines)
    if not lines:
        return []
    if batch_size < 1:
        raise ValueError("batch_size 必须 >= 1")

    protector = GlossaryProtector(glossary)
    protected_lines: list[str] = []
    mappings: list[dict[str, str]] = []
    for line in lines:
        protected, mapping = protector.protect(line)
        protected_lines.append(protected)
        mappings.append(mapping)

    raw_results = _run_batches(engine, protected_lines, batch_size, progress_callback)

    results: list[str] = [""] * len(lines)
    fallback_indices: list[int] = []
    for index, (raw, mapping) in enumerate(zip(raw_results, mappings)):
        restored, ok = protector.restore(raw, mapping)
        if ok and restored.strip():
            results[index] = restored
        else:
            fallback_indices.append(index)

    if not fallback_indices:
        return results

    # Fallback: translate the fragments around glossary terms and stitch fixed English in.
    fallback_unique: dict[str, None] = {}
    plans: list[tuple[int, list[tuple[str, str]]]] = []
    for index in fallback_indices:
        plan: list[tuple[str, str]] = []
        for kind, segment in protector.segment(lines[index]):
            if kind == "term":
                plan.append(("term", segment))
            elif CHINESE_RE.search(segment):
                core = segment.strip()
                if core:
                    plan.append(("translate", core))
                    fallback_unique.setdefault(core, None)
            else:
                fixed = segment.translate(_CJK_PUNCT_TRANS).strip()
                if fixed:
                    plan.append(("fixed", fixed))
        plans.append((index, plan))

    fallback_translations = (
        _run_batches(engine, list(fallback_unique), batch_size)
        if fallback_unique
        else []
    )
    fallback_map = dict(zip(fallback_unique, fallback_translations))
    for index, plan in plans:
        pieces: list[str] = []
        for kind, value in plan:
            if kind == "translate":
                pieces.append(fallback_map.get(value) or value)
            else:
                pieces.append(value)
        stitched = _join_fallback_pieces(pieces)
        results[index] = stitched or lines[index]
    return results


# ---------------------------------------------------------------------------
# Excel extraction / write-back
# ---------------------------------------------------------------------------


@dataclass
class WorkbookStats:
    sheets: int = 0
    scanned_cells: int = 0
    candidate_cells: int = 0
    unique_lines: int = 0
    translated_lines: int = 0
    translated_cells: int = 0
    formula_cells_skipped: int = 0


@dataclass
class WorkbookResult:
    input_path: Path
    output_path: Path
    stats: WorkbookStats
    copied_without_changes: bool = False
    elapsed_seconds: float = 0.0


def split_line_segments(text: str) -> list[tuple[bool, str]]:
    """Split text into (is_line_break, fragment) while preserving the exact break."""
    parts = LINE_BREAK_RE.split(text)
    return [(index % 2 == 1, part) for index, part in enumerate(parts) if part != ""]


def split_edge_whitespace(fragment: str) -> tuple[str, str, str]:
    match = EDGE_WS_RE.match(fragment)
    if not match:
        return "", fragment, ""
    return match.group(1), match.group(2), match.group(3)


def extract_translatable_cores(text: str) -> list[str]:
    cores: list[str] = []
    for is_break, fragment in split_line_segments(text):
        if is_break:
            continue
        _, core, _ = split_edge_whitespace(fragment)
        if core and CHINESE_RE.search(core):
            cores.append(core)
    return cores


def rebuild_cell_text(text: str, translations: Mapping[str, str]) -> str:
    pieces: list[str] = []
    for is_break, fragment in split_line_segments(text):
        if is_break:
            pieces.append(fragment)
            continue
        leading, core, trailing = split_edge_whitespace(fragment)
        if core and CHINESE_RE.search(core) and core in translations:
            pieces.append(leading + translations[core] + trailing)
        else:
            pieces.append(fragment)
    return "".join(pieces)


def _collect_workbook_targets(
    workbook: Any,
) -> tuple[list[tuple[Cell, str]], list[str], WorkbookStats]:
    targets: list[tuple[Cell, str]] = []
    unique: dict[str, None] = {}
    stats = WorkbookStats(sheets=len(workbook.worksheets))

    for worksheet in workbook.worksheets:
        for row in worksheet.iter_rows():
            for cell in row:
                value = cell.value
                if value is None:
                    continue
                stats.scanned_cells += 1
                if not isinstance(value, str):
                    continue
                if value.startswith("="):
                    stats.formula_cells_skipped += 1
                    continue
                if not CHINESE_RE.search(value):
                    continue
                stats.candidate_cells += 1
                targets.append((cell, value))
                for core in extract_translatable_cores(value):
                    unique.setdefault(core, None)

    stats.unique_lines = len(unique)
    return targets, list(unique), stats


def _copy_file_atomic(source: Path, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    handle, temp_name = tempfile.mkstemp(
        prefix=f".{destination.stem}.tmp-", suffix=".xlsx", dir=str(destination.parent)
    )
    os.close(handle)
    temp_path = Path(temp_name)
    try:
        shutil.copy2(source, temp_path)
        os.replace(temp_path, destination)
    except Exception:
        temp_path.unlink(missing_ok=True)
        raise


def _save_workbook_atomic(workbook: Any, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    handle, temp_name = tempfile.mkstemp(
        prefix=f".{destination.stem}.tmp-", suffix=".xlsx", dir=str(destination.parent)
    )
    os.close(handle)
    temp_path = Path(temp_name)
    try:
        workbook.save(str(temp_path))
        os.replace(temp_path, destination)
    except Exception:
        temp_path.unlink(missing_ok=True)
        raise


def process_workbook(
    input_path: Path | str,
    output_path: Path | str | None = None,
    *,
    engine: TranslationEngine | None = None,
    glossary: Mapping[str, str] | None = None,
    batch_size: int = DEFAULT_BATCH_SIZE,
    progress_callback: ProgressCallback | None = None,
    on_scanned: ScannedCallback | None = None,
) -> WorkbookResult:
    """Translate one .xlsx workbook and write <stem>_EN.xlsx next to it."""
    started = time.perf_counter()
    source = Path(input_path).expanduser().resolve()
    if not source.is_file():
        raise TranslatorError(f"文件不存在: {source}")
    if source.suffix.lower() != ".xlsx":
        raise TranslatorError(f"仅支持 .xlsx 文件: {source}")
    destination = (
        Path(output_path).expanduser().resolve()
        if output_path is not None
        else output_path_for(source).resolve()
    )
    if destination == source:
        raise TranslatorError("输出路径不能与输入路径相同。")
    if batch_size < 1:
        raise ValueError("batch_size 必须 >= 1")

    try:
        workbook = load_workbook(filename=str(source))
    except Exception as exc:
        raise TranslatorError(
            f"无法读取 Excel 文件（文件损坏、被占用或不是有效的 .xlsx）: {exc}"
        ) from exc

    try:
        targets, unique_lines, stats = _collect_workbook_targets(workbook)
        if on_scanned is not None:
            on_scanned(stats)

        if not unique_lines:
            _copy_file_atomic(source, destination)
            return WorkbookResult(
                input_path=source,
                output_path=destination,
                stats=stats,
                copied_without_changes=True,
                elapsed_seconds=time.perf_counter() - started,
            )

        active_engine = engine
        if active_engine is None:
            active_engine = CTranslate2Engine(default_model_dir(), batch_size=batch_size)

        translated_lines = translate_unique_lines(
            unique_lines,
            active_engine,
            glossary=glossary,
            batch_size=batch_size,
            progress_callback=progress_callback,
        )
        stats.translated_lines = len(translated_lines)
        translation_map = dict(zip(unique_lines, translated_lines))

        for cell, original in targets:
            updated = rebuild_cell_text(original, translation_map)
            if updated != original:
                cell.value = updated
                stats.translated_cells += 1

        _save_workbook_atomic(workbook, destination)
        return WorkbookResult(
            input_path=source,
            output_path=destination,
            stats=stats,
            copied_without_changes=False,
            elapsed_seconds=time.perf_counter() - started,
        )
    finally:
        workbook.close()


# ---------------------------------------------------------------------------
# Console / CLI helpers
# ---------------------------------------------------------------------------


class ConsoleProgress:
    """Simple ASCII progress bar that works in TTY and redirected logs."""

    def __init__(self, stream: Any = None, width: int = 28) -> None:
        self.stream = stream if stream is not None else sys.stdout
        self.width = max(8, int(width))
        self.interactive = bool(getattr(self.stream, "isatty", lambda: False)())
        self._last_length = 0

    def update(self, done: int, total: int) -> None:
        ratio = (done / total) if total else 1.0
        ratio = max(0.0, min(1.0, ratio))
        filled = int(round(ratio * self.width))
        bar = "#" * filled + "-" * (self.width - filled)
        line = f"  翻译进度: [{bar}] {done}/{total} ({ratio * 100:5.1f}%)"
        if self.interactive:
            padding = max(0, self._last_length - len(line))
            self.stream.write("\r" + line + " " * padding)
            self.stream.flush()
            self._last_length = len(line)
        else:
            self.stream.write(line + "\n")
            self.stream.flush()

    def finish(self) -> None:
        if self.interactive and self._last_length:
            self.stream.write("\n")
            self.stream.flush()
            self._last_length = 0


def parse_dragged_paths(raw: str, *, windows: bool | None = None) -> list[str]:
    """Parse a line of dragged/quoted file paths pasted into the console."""
    if not raw or not raw.strip():
        return []
    if windows is None:
        windows = os.name == "nt"
    try:
        tokens = shlex.split(raw, posix=not windows)
    except ValueError:
        tokens = raw.split()
    paths: list[str] = []
    for token in tokens:
        cleaned = token.strip()
        if len(cleaned) >= 2 and cleaned[0] == cleaned[-1] and cleaned[0] in "\"'":
            cleaned = cleaned[1:-1]
        cleaned = cleaned.strip()
        if cleaned:
            paths.append(cleaned)
    return paths


def validate_input_files(
    raw_files: Iterable[str],
) -> tuple[list[Path], list[tuple[str, str]]]:
    valid: list[Path] = []
    invalid: list[tuple[str, str]] = []
    seen: set[str] = set()
    for raw in raw_files:
        text = str(raw).strip().strip('"').strip("'").strip()
        if not text:
            continue
        path = Path(os.path.expandvars(os.path.expanduser(text)))
        if path.name.startswith("~$"):
            invalid.append((text, "Excel 临时锁文件，已跳过"))
            continue
        if path.suffix.lower() != ".xlsx":
            invalid.append((text, "仅支持 .xlsx 文件"))
            continue
        if not path.exists():
            invalid.append((text, "文件不存在"))
            continue
        if not path.is_file():
            invalid.append((text, "不是文件"))
            continue
        resolved = path.resolve()
        key = str(resolved).lower() if os.name == "nt" else str(resolved)
        if key in seen:
            continue
        seen.add(key)
        valid.append(resolved)
    return valid, invalid


def _configure_console() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(errors="replace")
        except Exception:
            pass


def _print_banner() -> None:
    print("=" * 60)
    print("  ExcelTranslator - 离线 Excel 中译英工具")
    print("  模型: Helsinki-NLP/opus-mt-zh-en (CTranslate2 int8, CPU)")
    print("=" * 60)


def _pause_before_exit(success: bool) -> None:
    message = (
        "全部完成，按回车键退出..."
        if success
        else "处理结束（存在错误），按回车键退出..."
    )
    try:
        input(message)
    except (EOFError, KeyboardInterrupt):
        print()


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog=APP_NAME,
        description="离线将 .xlsx 中的中文/中英混杂内容翻译为英文，输出 <原名>_EN.xlsx。",
    )
    parser.add_argument(
        "files",
        nargs="*",
        help="要处理的 .xlsx 文件（支持把多个文件拖到 exe 图标上）",
    )
    parser.add_argument(
        "--no-pause",
        action="store_true",
        help="处理结束后不等待按回车（供脚本/CI 使用）",
    )
    parser.add_argument(
        "--model-dir",
        type=Path,
        default=None,
        help="CTranslate2 模型目录（默认: 程序目录/models/zh-en）",
    )
    parser.add_argument(
        "--glossary",
        type=Path,
        default=None,
        help="术语表 JSON 路径（默认: 程序目录/glossary.json）",
    )
    parser.add_argument(
        "--batch-size",
        type=int,
        default=DEFAULT_BATCH_SIZE,
        help=f"批处理大小（默认 {DEFAULT_BATCH_SIZE}）",
    )
    parser.add_argument(
        "--beam-size",
        type=int,
        default=DEFAULT_BEAM_SIZE,
        help=f"束搜索宽度（默认 {DEFAULT_BEAM_SIZE}）",
    )
    parser.add_argument(
        "--intra-threads",
        type=int,
        default=0,
        help="单实例 CPU 线程数（默认按核心数自动设置）",
    )
    parser.add_argument(
        "--inter-threads",
        type=int,
        default=0,
        help="并发翻译实例数（默认按核心数自动设置）",
    )
    return parser


def _process_cli_files(raw_files: Sequence[str], args: argparse.Namespace) -> int:
    valid_files, invalid = validate_input_files(raw_files)
    for name, reason in invalid:
        print(f"[跳过] {name}: {reason}")
    if not valid_files:
        print("没有可处理的 .xlsx 文件。")
        return 1

    glossary_path = args.glossary if args.glossary is not None else default_glossary_path()
    try:
        glossary = load_glossary(glossary_path)
    except GlossaryError as exc:
        print(f"[警告] 术语表无效，已忽略: {exc}")
        glossary = {}
    if glossary:
        print(f"已加载术语表: {glossary_path}（{len(glossary)} 条）")

    model_dir = args.model_dir if args.model_dir is not None else default_model_dir()
    print(f"正在加载翻译模型: {model_dir}")
    engine = CTranslate2Engine(
        model_dir,
        intra_threads=args.intra_threads or None,
        inter_threads=args.inter_threads or None,
        beam_size=args.beam_size,
        batch_size=args.batch_size,
    )
    print(
        f"模型加载完成（intra_threads={engine.intra_threads}, "
        f"inter_threads={engine.inter_threads}）"
    )

    successes: list[WorkbookResult] = []
    failures: list[tuple[Path, str]] = []

    for index, path in enumerate(valid_files, 1):
        print(f"\n[{index}/{len(valid_files)}] 文件: {path.name}")
        progress = ConsoleProgress()

        def on_scanned(stats: WorkbookStats, _progress: ConsoleProgress = progress) -> None:
            print(
                f"  工作表 {stats.sheets} 个 | 待翻译单元格 {stats.candidate_cells} 个 | "
                f"去重后待翻译条目 {stats.unique_lines} 条"
            )
            if stats.unique_lines:
                _progress.update(0, stats.unique_lines)

        result: WorkbookResult | None = None
        error: Exception | None = None
        try:
            result = process_workbook(
                path,
                engine=engine,
                glossary=glossary,
                batch_size=args.batch_size,
                progress_callback=progress.update,
                on_scanned=on_scanned,
            )
        except Exception as exc:
            error = exc
        finally:
            progress.finish()
        if error is not None or result is None:
            message = str(error) if error is not None else "未知错误"
            failures.append((path, message))
            print(f"  [失败] {message}")
            continue
        successes.append(result)
        if result.copied_without_changes:
            print("  未发现需要翻译的中文内容，已复制原文件。")
        else:
            print(
                f"  已翻译 {result.stats.translated_cells}/{result.stats.candidate_cells} 个单元格，"
                f"耗时 {result.elapsed_seconds:.2f} 秒"
            )
        print(f"  输出: {result.output_path}")

    print("\n" + "=" * 60)
    print(f"处理完成: 成功 {len(successes)} 个，失败 {len(failures)} 个")
    for result in successes:
        print(f"  [成功] {result.output_path}")
    for path, error in failures:
        print(f"  [失败] {path} -> {error}")
    print("=" * 60)
    return 0 if not failures else 1


def main(argv: Sequence[str] | None = None) -> int:
    _configure_console()
    parser = _build_parser()
    args = parser.parse_args(argv)
    if args.batch_size < 1:
        parser.error("--batch-size 必须 >= 1")
    if args.beam_size < 1:
        parser.error("--beam-size 必须 >= 1")
    if args.intra_threads < 0 or args.inter_threads < 0:
        parser.error("--intra-threads / --inter-threads 不能为负数")

    if args.files:
        raw_files = list(args.files)
        _print_banner()
    else:
        _print_banner()
        print("请把 .xlsx 文件拖到本窗口（或直接拖到 ExcelTranslator.exe 图标上），然后按回车。")
        print("提示: 可以一次拖入多个文件。")
        try:
            raw = input("文件路径（直接回车退出）: ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            return 0
        if not raw:
            print("未选择文件，已退出。")
            return 0
        raw_files = parse_dragged_paths(raw)

    exit_code = 1
    try:
        exit_code = _process_cli_files(raw_files, args)
    except KeyboardInterrupt:
        print("\n已取消。")
        exit_code = 130
    except Exception as exc:
        print(f"\n[错误] {exc}")
        exit_code = 1
    finally:
        if not args.no_pause:
            _pause_before_exit(exit_code == 0)
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
