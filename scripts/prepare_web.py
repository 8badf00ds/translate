#!/usr/bin/env python3
"""Fetch the offline web POC assets (browser JS libs + ONNX translation model)."""
from __future__ import annotations

import argparse
import os
import shutil
import sys
import urllib.request
import zipfile
from pathlib import Path

os.environ["HF_HUB_DISABLE_XET"] = "1"

ROOT = Path(__file__).resolve().parent.parent
WEB_DIR = ROOT / "web"
MODEL_REPO = "onnx-community/opus-mt-zh-en"
MODEL_REVISION = "8e3032ebeebbacda779fe95efa64c03b962f83f3"
MODEL_FILES = (
    "config.json",
    "generation_config.json",
    "special_tokens_map.json",
    "tokenizer.json",
    "tokenizer_config.json",
    "vocab.json",
    "source.spm",
    "target.spm",
    "onnx/encoder_model_quantized.onnx",
    "onnx/decoder_model_merged_quantized.onnx",
)
VENDOR_BASE = "https://cdn.jsdelivr.net/npm/"
VENDOR_FILES = {
    "vendor/transformers.web.min.js": "@huggingface/transformers@3.7.2/dist/transformers.web.min.js",
    "vendor/ort/ort.all.min.mjs": "onnxruntime-web@1.22.0-dev.20250409-89f8206ba4/dist/ort.all.min.mjs",
    "vendor/ort-wasm-simd-threaded.jsep.mjs": "@huggingface/transformers@3.7.2/dist/ort-wasm-simd-threaded.jsep.mjs",
    "vendor/ort-wasm-simd-threaded.jsep.wasm": "@huggingface/transformers@3.7.2/dist/ort-wasm-simd-threaded.jsep.wasm",
    "vendor/exceljs.min.js": "exceljs@4.4.0/dist/exceljs.min.js",
}
_ORT_COMMON = "onnxruntime-common@1.22.0-dev.20250409-89f8206ba4"
for _name in (
    "backend.js", "backend-impl.js", "env.js", "env-impl.js", "index.js",
    "inference-session.js", "inference-session-impl.js", "onnx-model.js", "onnx-value.js",
    "tensor.js", "tensor-conversion.js", "tensor-conversion-impl.js", "tensor-factory.js",
    "tensor-factory-impl.js", "tensor-impl.js", "tensor-impl-type-mapping.js",
    "tensor-utils.js", "tensor-utils-impl.js", "trace.js", "type-helper.js", "version.js",
):
    VENDOR_FILES[f"vendor/ort-common/esm/{_name}"] = f"{_ORT_COMMON}/dist/esm/{_name}"

EXPECTED_VENDOR_SIZES = {
    "vendor/exceljs.min.js": 947702,
    "vendor/ort-common/esm/backend-impl.js": 5339,
    "vendor/ort-common/esm/backend.js": 184,
    "vendor/ort-common/esm/env-impl.js": 848,
    "vendor/ort-common/esm/env.js": 262,
    "vendor/ort-common/esm/index.js": 1036,
    "vendor/ort-common/esm/inference-session-impl.js": 8461,
    "vendor/ort-common/esm/inference-session.js": 348,
    "vendor/ort-common/esm/onnx-model.js": 145,
    "vendor/ort-common/esm/onnx-value.js": 145,
    "vendor/ort-common/esm/tensor-conversion-impl.js": 7938,
    "vendor/ort-common/esm/tensor-conversion.js": 152,
    "vendor/ort-common/esm/tensor-factory-impl.js": 11002,
    "vendor/ort-common/esm/tensor-factory.js": 149,
    "vendor/ort-common/esm/tensor-impl-type-mapping.js": 2706,
    "vendor/ort-common/esm/tensor-impl.js": 16091,
    "vendor/ort-common/esm/tensor-utils-impl.js": 1920,
    "vendor/ort-common/esm/tensor-utils.js": 147,
    "vendor/ort-common/esm/tensor.js": 286,
    "vendor/ort-common/esm/trace.js": 1392,
    "vendor/ort-common/esm/type-helper.js": 146,
    "vendor/ort-common/esm/version.js": 287,
    "vendor/ort-wasm-simd-threaded.jsep.mjs": 44484,
    "vendor/ort-wasm-simd-threaded.jsep.wasm": 21596019,
    "vendor/ort/ort.all.min.mjs": 789326,
    "vendor/transformers.web.min.js": 453561,
}



def _configure_console() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(errors="replace")
        except Exception:
            pass


def prepare_model(destination: Path) -> None:
    try:
        from huggingface_hub import hf_hub_download
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("缺少 huggingface_hub，请先 pip install huggingface_hub") from exc

    destination.mkdir(parents=True, exist_ok=True)
    for filename in MODEL_FILES:
        target = destination / filename
        if target.is_file() and target.stat().st_size > 0:
            print(f"[model] cached: {filename}")
            continue
        print(f"[model] download: {filename}")
        target.parent.mkdir(parents=True, exist_ok=True)
        last_error: Exception | None = None
        for attempt in range(1, 9):
            try:
                source = hf_hub_download(
                    repo_id=MODEL_REPO,
                    filename=filename,
                    revision=MODEL_REVISION,
                    local_dir=str(destination.parent / "_hub_cache"),
                )
                shutil.copy2(source, target)
                last_error = None
                break
            except Exception as exc:
                last_error = exc
                print(f"[model] retry {attempt}/8: {type(exc).__name__}", flush=True)
        if last_error is not None:
            raise RuntimeError(f"下载模型文件失败 {filename}: {last_error}") from last_error

    # hf_hub_download keeps a full duplicate in local_dir/.cache; remove it after copying.
    shutil.rmtree(destination.parent / "_hub_cache", ignore_errors=True)


def prepare_vendor(destination: Path) -> None:
    destination.mkdir(parents=True, exist_ok=True)
    for relative, remote in VENDOR_FILES.items():
        target = destination.parent / relative
        expected = EXPECTED_VENDOR_SIZES.get(relative)
        if target.is_file() and target.stat().st_size > 0 and (expected is None or target.stat().st_size == expected):
            print(f"[vendor] cached: {relative}")
            continue
        url = VENDOR_BASE + remote
        print(f"[vendor] download: {url}")
        target.parent.mkdir(parents=True, exist_ok=True)
        last_error: Exception | None = None
        for attempt in range(1, 6):
            try:
                with urllib.request.urlopen(url, timeout=120) as response, open(target, "wb") as out:
                    shutil.copyfileobj(response, out)
                if expected is not None and target.stat().st_size != expected:
                    raise IOError(
                        f"incomplete file: got {target.stat().st_size}, expected {expected}"
                    )
                last_error = None
                break
            except Exception as exc:
                last_error = exc
                print(f"[vendor] retry {attempt}/5: {type(exc).__name__}", flush=True)
        if last_error is not None:
            raise RuntimeError(f"下载前端文件失败 {relative}: {last_error}") from last_error


def verify(web_dir: Path) -> None:
    missing = [name for name in MODEL_FILES if not (web_dir / "models" / "opus-mt-zh-en" / name).is_file()]
    missing += [
        relative
        for relative in VENDOR_FILES
        if not (web_dir / relative).is_file()
    ]
    if missing:
        raise RuntimeError("文件缺失: " + ", ".join(missing))
    wrong = [
        f"{relative}={ (web_dir / relative).stat().st_size }/{expected}"
        for relative, expected in EXPECTED_VENDOR_SIZES.items()
        if (web_dir / relative).is_file()
        and (web_dir / relative).stat().st_size != expected
    ]
    if wrong:
        raise RuntimeError("前端文件大小不匹配: " + ", ".join(wrong))
    total = sum(p.stat().st_size for p in web_dir.rglob("*") if p.is_file())
    print(f"[verify] web assets ready: {total / (1024 * 1024):.1f} MB")


def make_zip(web_dir: Path, output: Path) -> Path:
    output.parent.mkdir(parents=True, exist_ok=True)
    if output.exists():
        output.unlink()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
        for path in sorted(web_dir.rglob("*")):
            if path.is_file():
                arcname = "ExcelTranslatorWeb/" + path.relative_to(web_dir).as_posix()
                archive.write(path, arcname)
    print(f"[zip] {output} ({output.stat().st_size / (1024 * 1024):.1f} MB)")
    return output


def main(argv: list[str] | None = None) -> int:
    _configure_console()
    parser = argparse.ArgumentParser(description="准备离线浏览器版翻译工具资源。")
    parser.add_argument("--web-dir", type=Path, default=WEB_DIR)
    parser.add_argument("--output", type=Path, default=ROOT / "dist" / "ExcelTranslatorWeb.zip")
    parser.add_argument("--no-zip", action="store_true")
    args = parser.parse_args(argv)

    web_dir = args.web_dir.resolve()
    try:
        prepare_model(web_dir / "models" / "opus-mt-zh-en")
        prepare_vendor(web_dir / "vendor")
        example_glossary = ROOT / "glossary.example.json"
        web_glossary = web_dir / "glossary.json"
        if example_glossary.is_file() and not web_glossary.exists():
            shutil.copy2(example_glossary, web_glossary)
        verify(web_dir)
        if not args.no_zip:
            make_zip(web_dir, args.output.resolve())
    except Exception as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
