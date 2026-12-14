#!/usr/bin/env python3
"""Download Helsinki-NLP/opus-mt-zh-en and convert it to CTranslate2 int8.

This script is only used at build time. The runtime application never imports
torch, transformers or huggingface_hub.
"""
from __future__ import annotations

import argparse
import importlib.metadata
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

# Use plain HTTP downloads instead of Xet; this is more reliable behind proxies
# and on shared CI networks. Must be set before huggingface_hub is imported.
os.environ["HF_HUB_DISABLE_XET"] = "1"

ROOT = Path(__file__).resolve().parent.parent
MODEL_ID = "Helsinki-NLP/opus-mt-zh-en"
MODEL_REVISION = "cf109095479db38d6df799875e34039d4938aaa6"
QUANTIZATION = "int8"
REQUIRED_FILES = ("model.bin", "config.json", "source.spm", "target.spm")
DOWNLOAD_FILES = (
    "config.json",
    "generation_config.json",
    "tokenizer_config.json",
    "vocab.json",
    "metadata.json",
    "source.spm",
    "target.spm",
    "pytorch_model.bin",
)
DEFAULT_OUTPUT_DIR = ROOT / "models" / "zh-en"


def _configure_console() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(errors="replace")
        except Exception:
            pass


def is_model_ready(output_dir: Path | str) -> bool:
    path = Path(output_dir)
    return all(
        (path / name).is_file() and (path / name).stat().st_size > 0
        for name in REQUIRED_FILES
    )


def _dir_size_mb(path: Path) -> float:
    total = sum(item.stat().st_size for item in path.rglob("*") if item.is_file())
    return total / (1024 * 1024)


def _find_converter() -> str:
    exe_name = "ct2-transformers-converter.exe" if os.name == "nt" else "ct2-transformers-converter"
    script_dir = "Scripts" if os.name == "nt" else "bin"
    # Do not call resolve() here: a venv's python is often a symlink to the base
    # interpreter, and resolving it would point at the wrong bin directory.
    candidates = [
        Path(sys.executable).parent / exe_name,
        Path(sys.prefix) / script_dir / exe_name,
    ]
    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    found = shutil.which("ct2-transformers-converter")
    if found:
        return found
    raise RuntimeError(
        "找不到 ct2-transformers-converter。请先安装构建依赖：\n"
        "  python -m pip install -r requirements-build.txt"
    )


def _download_source_files(source_dir: Path, model_id: str, revision: str) -> None:
    try:
        from huggingface_hub import snapshot_download
    except ImportError as exc:  # pragma: no cover - build environment issue
        raise RuntimeError(
            "缺少 huggingface_hub，请先安装构建依赖：python -m pip install -r requirements-build.txt"
        ) from exc

    print(f"[download] {model_id} @ {revision[:12]} -> {source_dir}")
    try:
        snapshot_download(
            repo_id=model_id,
            revision=revision,
            local_dir=str(source_dir),
            allow_patterns=list(DOWNLOAD_FILES),
            max_workers=4,
        )
    except Exception as exc:
        raise RuntimeError(
            f"下载模型失败: {exc}\n"
            "请检查网络或代理；国内网络可尝试设置 HF_ENDPOINT=https://hf-mirror.com 后重试。"
        ) from exc

    missing = [name for name in DOWNLOAD_FILES if not (source_dir / name).is_file()]
    if missing:
        raise RuntimeError(f"模型下载不完整，缺少文件: {', '.join(missing)}")


def convert_to_ctranslate2(
    source_dir: Path | str,
    output_dir: Path | str,
    *,
    quantization: str = QUANTIZATION,
    model_id: str = MODEL_ID,
    revision: str = MODEL_REVISION,
) -> Path:
    source = Path(source_dir).resolve()
    destination = Path(output_dir).resolve()
    destination.parent.mkdir(parents=True, exist_ok=True)
    converter = _find_converter()

    temp_output = destination.parent / f".{destination.name}.tmp-{os.getpid()}-{int(time.time())}"
    if temp_output.exists():
        shutil.rmtree(temp_output, ignore_errors=True)

    command = [
        converter,
        "--model",
        str(source),
        "--output_dir",
        str(temp_output),
        "--quantization",
        quantization,
        "--copy_files",
        "source.spm",
        "target.spm",
        "--force",
    ]
    print(f"[convert] quantization={quantization} -> {destination}")
    try:
        subprocess.run(command, check=True)
        # Explicitly copy tokenizers as well; do not rely only on --copy_files.
        for name in ("source.spm", "target.spm"):
            shutil.copy2(source / name, temp_output / name)

        missing = [name for name in REQUIRED_FILES if not (temp_output / name).is_file()]
        if missing:
            raise RuntimeError(f"模型转换结果不完整，缺少文件: {', '.join(missing)}")

        info = {
            "model_id": model_id,
            "revision": revision,
            "quantization": quantization,
            "converter": "ct2-transformers-converter",
            "ctranslate2_version": importlib.metadata.version("ctranslate2"),
            "transformers_version": importlib.metadata.version("transformers"),
        }
        (temp_output / ".model_info.json").write_text(
            json.dumps(info, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )

        if destination.exists():
            shutil.rmtree(destination)
        os.replace(temp_output, destination)
    except subprocess.CalledProcessError as exc:
        raise RuntimeError(
            f"ct2-transformers-converter 执行失败（退出码 {exc.returncode}）。"
        ) from exc
    finally:
        if temp_output.exists():
            shutil.rmtree(temp_output, ignore_errors=True)
    return destination


def ensure_model(
    output_dir: Path | str = DEFAULT_OUTPUT_DIR,
    *,
    model_id: str = MODEL_ID,
    revision: str = MODEL_REVISION,
    quantization: str = QUANTIZATION,
    force: bool = False,
) -> Path:
    """Make sure a usable converted model exists; skip conversion when cached."""
    destination = Path(output_dir).resolve()
    if not force and is_model_ready(destination):
        print(
            f"[model] 已存在可用模型，跳过转换: {destination} "
            f"({_dir_size_mb(destination):.1f} MB)"
        )
        return destination

    print(f"[model] 准备模型 {model_id}（{quantization}）-> {destination}")
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="opus-mt-zh-en-src-") as temp_dir:
        source_dir = Path(temp_dir) / "src"
        source_dir.mkdir(parents=True, exist_ok=True)
        _download_source_files(source_dir, model_id, revision)
        convert_to_ctranslate2(
            source_dir,
            destination,
            quantization=quantization,
            model_id=model_id,
            revision=revision,
        )
    print(f"[model] 完成: {destination}（{_dir_size_mb(destination):.1f} MB）")
    return destination


def main(argv: list[str] | None = None) -> int:
    _configure_console()
    parser = argparse.ArgumentParser(
        description="下载 Helsinki-NLP/opus-mt-zh-en 并转换为 CTranslate2 int8 模型。"
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help=f"转换后的模型输出目录（默认: {DEFAULT_OUTPUT_DIR}）",
    )
    parser.add_argument("--model", default=MODEL_ID, help="Hugging Face 模型 ID")
    parser.add_argument("--revision", default=MODEL_REVISION, help="模型仓库 commit/revision")
    parser.add_argument(
        "--quantization",
        default=QUANTIZATION,
        help=f"量化类型（默认 {QUANTIZATION}，运行时按 int8 加载）",
    )
    parser.add_argument("--force", action="store_true", help="即使已有模型也强制重新转换")
    args = parser.parse_args(argv)

    try:
        ensure_model(
            args.output_dir,
            model_id=args.model,
            revision=args.revision,
            quantization=args.quantization,
            force=args.force,
        )
    except Exception as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
