#!/usr/bin/env python3
"""Build the portable ExcelTranslator package with PyInstaller --onedir.

Both build_win.bat and the GitHub Actions workflow call this script so the
packaging logic lives in one place.
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import os
import platform
import shutil
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from prepare_model import DEFAULT_OUTPUT_DIR as DEFAULT_MODEL_DIR, ensure_model, is_model_ready
from src.translator import DEFAULT_GLOSSARY

APP_NAME = "ExcelTranslator"
RUNTIME_PACKAGES = ("ctranslate2", "sentencepiece", "openpyxl", "PyInstaller")
# Build-time-only packages that must never leak into the portable runtime.
EXCLUDED_MODULES = (
    "torch",
    "transformers",
    "huggingface_hub",
    "tokenizers",
    "safetensors",
    "tensorflow",
    "matplotlib",
    "pandas",
    "scipy",
    "PIL",
    "tkinter",
    "IPython",
    "pytest",
)


def _configure_console() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(errors="replace")
        except Exception:
            pass


def _dir_size_mb(path: Path) -> float:
    total = sum(item.stat().st_size for item in path.rglob("*") if item.is_file())
    return total / (1024 * 1024)


def _check_environment(allow_non_windows: bool) -> None:
    if sys.version_info < (3, 11):
        raise RuntimeError("需要 Python 3.11 或更高版本（torch 2.15 / transformers 5.x 的最低要求）。")
    if struct.calcsize("P") * 8 != 64:
        raise RuntimeError("需要 64 位 Python；请安装 64 位（x64）Python 3.11。")
    if platform.system() != "Windows" and not allow_non_windows:
        raise RuntimeError(
            "PyInstaller 不支持交叉编译，Windows 绿色包必须在 Windows 上构建。\n"
            "请在 Windows 上运行 build_win.bat，或使用 GitHub Actions 的 windows-latest 工作流；\n"
            "仅做本机冒烟验证时可加 --allow-non-windows（产物不是 Windows exe）。"
        )
    missing = [name for name in RUNTIME_PACKAGES if importlib.util.find_spec(name) is None]
    if missing:
        raise RuntimeError(
            "缺少构建/运行依赖: "
            + ", ".join(missing)
            + "\n请先执行: python -m pip install -r requirements-build.txt"
        )


def _run_tests(model_dir: Path) -> None:
    print("[test] 运行自动化测试（逻辑测试 + 真实模型 smoke test）...")
    env = os.environ.copy()
    env["EXCEL_TRANSLATOR_MODEL_DIR"] = str(model_dir)
    subprocess.run(
        [sys.executable, "-m", "unittest", "discover", "-s", "tests", "-t", ".", "-v"],
        cwd=str(ROOT),
        env=env,
        check=True,
    )


def _extra_runtime_binaries() -> list[tuple[Path, str]]:
    """Collect DLLs from sibling *.libs directories that must sit in _internal/.

    The sentencepiece Windows wheel stores msvcp140-*.dll and vcomp140-*.dll in
    site-packages/sentencepiece.libs. PyInstaller preserves that subdirectory
    inside _internal/, where the Windows loader does not look when importing
    _sentencepiece.pyd. Adding them explicitly to the top-level directory fixes
    "DLL load failed while importing _sentencepiece".
    """
    extras: list[tuple[Path, str]] = []
    spec = importlib.util.find_spec("sentencepiece")
    if spec is None or not spec.origin:
        return extras
    site_packages = Path(spec.origin).resolve().parent.parent
    libs_dir = site_packages / "sentencepiece.libs"
    if not libs_dir.is_dir():
        return extras
    for pattern in ("*.dll", "*.so*", "*.dylib"):
        for library in sorted(libs_dir.glob(pattern)):
            if library.is_file():
                extras.append((library, "."))
    return extras


def _ensure_extra_runtime_binaries(app_dir: Path, extras: list[tuple[Path, str]]) -> None:
    internal_dir = app_dir / "_internal"
    if not internal_dir.is_dir():
        return
    for library, _ in extras:
        target = internal_dir / library.name
        if not target.exists():
            shutil.copy2(library, target)


def _run_pyinstaller(dist_dir: Path, work_dir: Path) -> Path:
    pyinstaller_work = work_dir / "pyinstaller"
    spec_dir = work_dir / "spec"
    pyinstaller_work.mkdir(parents=True, exist_ok=True)
    spec_dir.mkdir(parents=True, exist_ok=True)
    extra_binaries = _extra_runtime_binaries()
    if extra_binaries:
        print(
            "[package] 额外收集运行时库到 _internal/: "
            + ", ".join(library.name for library, _ in extra_binaries)
        )

    command = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onedir",
        "--console",
        "--name",
        APP_NAME,
        "--distpath",
        str(dist_dir),
        "--workpath",
        str(pyinstaller_work),
        "--specpath",
        str(spec_dir),
        "--collect-binaries",
        "ctranslate2",
        "--collect-data",
        "ctranslate2",
        "--collect-data",
        "sentencepiece",
        "--hidden-import",
        "ctranslate2._ext",
        "--exclude-module",
        "torch",
        "--exclude-module",
        "transformers",
    ]
    for module in EXCLUDED_MODULES[2:]:
        command.extend(["--exclude-module", module])
    for library, destination in extra_binaries:
        command.extend(["--add-binary", f"{library}{os.pathsep}{destination}"])
    command.append(str(ROOT / "src" / "translator.py"))

    print("[package] 运行 PyInstaller --onedir ...")
    print("          " + " ".join(command))
    subprocess.run(command, cwd=str(ROOT), check=True)
    app_dir = dist_dir / APP_NAME
    if not app_dir.is_dir():
        raise RuntimeError(f"PyInstaller 未生成预期目录: {app_dir}")
    _ensure_extra_runtime_binaries(app_dir, extra_binaries)
    return app_dir


def _copy_assets(app_dir: Path, model_dir: Path) -> None:
    print("[package] 复制模型、术语表与使用说明 ...")
    target_model_dir = app_dir / "models" / "zh-en"
    if target_model_dir.exists():
        shutil.rmtree(target_model_dir)
    shutil.copytree(
        model_dir,
        target_model_dir,
        ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".DS_Store"),
    )

    local_glossary = ROOT / "glossary.json"
    example_glossary = ROOT / "glossary.example.json"
    glossary_source = local_glossary if local_glossary.is_file() else example_glossary
    shutil.copy2(glossary_source, app_dir / "glossary.json")
    shutil.copy2(example_glossary, app_dir / "glossary.example.json")
    (app_dir / "glossary.default.json").write_text(
        json.dumps(DEFAULT_GLOSSARY, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    for name in ("使用说明.txt", "THIRD_PARTY_NOTICES.txt", "diagnose.bat", "start.bat"):
        source = ROOT / name
        if source.is_file():
            shutil.copy2(source, app_dir / name)

    # Remove macOS metadata files that may have been copied from the repo.
    for junk in app_dir.rglob(".DS_Store"):
        junk.unlink(missing_ok=True)


def _normalize_zip_attributes(zip_path: Path) -> None:
    """Write clean DOS attributes so Windows Explorer extracts normal files.

    Python's make_archive on Windows can preserve hidden/system/directory bits
    from st_file_attributes. A file marked as a directory or hidden can trigger
    "Windows cannot access the specified device, path, or file" for a standard
    user. Normalize every entry to ARCHIVE (files) or DIRECTORY (folders).
    """
    normalized = zip_path.with_name(zip_path.stem + ".normalized.zip")
    try:
        with zipfile.ZipFile(zip_path, "r") as source, zipfile.ZipFile(
            normalized, "w"
        ) as target:
            for info in source.infolist():
                data = source.read(info.filename)
                clean = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                clean.compress_type = info.compress_type
                clean.create_system = 0  # DOS/Windows attributes
                clean.external_attr = (0x10 if info.is_dir() else 0x20) << 16
                target.writestr(clean, data)
        os.replace(normalized, zip_path)
    except Exception:
        normalized.unlink(missing_ok=True)
        raise


def _make_zip(dist_dir: Path, app_dir: Path, zip_name: str) -> Path:
    zip_path = dist_dir / zip_name
    if zip_path.exists():
        zip_path.unlink()
    base_name = zip_path.with_suffix("") if zip_path.suffix.lower() == ".zip" else zip_path
    archive = shutil.make_archive(
        str(base_name), "zip", root_dir=str(dist_dir), base_dir=app_dir.name
    )
    result = Path(archive)
    _normalize_zip_attributes(result)
    return result


def main(argv: list[str] | None = None) -> int:
    _configure_console()
    parser = argparse.ArgumentParser(description="构建 ExcelTranslator 便携绿色包。")
    parser.add_argument("--dist-dir", type=Path, default=ROOT / "dist", help="输出目录（默认 dist/）")
    parser.add_argument("--work-dir", type=Path, default=ROOT / "build", help="PyInstaller 临时目录")
    parser.add_argument("--model-dir", type=Path, default=DEFAULT_MODEL_DIR, help="CTranslate2 模型目录")
    parser.add_argument("--skip-tests", action="store_true", help="跳过自动化测试")
    parser.add_argument("--skip-model", action="store_true", help="不下载/转换模型，要求模型已存在")
    parser.add_argument("--force-model", action="store_true", help="强制重新下载并转换模型")
    parser.add_argument("--no-zip", action="store_true", help="只生成目录，不压缩 zip")
    parser.add_argument("--zip-name", default=None, help="zip 文件名（默认 Windows: ExcelTranslator-win-x64.zip）")
    parser.add_argument(
        "--allow-non-windows",
        action="store_true",
        help="仅用于非 Windows 机器的本机冒烟验证（产物不是 Windows exe）",
    )
    args = parser.parse_args(argv)

    try:
        _check_environment(args.allow_non_windows)
        model_dir = args.model_dir.resolve()
        if args.skip_model:
            if not is_model_ready(model_dir):
                raise RuntimeError(f"模型不存在或不完整: {model_dir}")
            print(f"[model] 使用已有模型: {model_dir}")
        else:
            ensure_model(model_dir, force=args.force_model)

        if not args.skip_tests:
            _run_tests(model_dir)

        dist_dir = args.dist_dir.resolve()
        work_dir = args.work_dir.resolve()
        dist_dir.mkdir(parents=True, exist_ok=True)
        work_dir.mkdir(parents=True, exist_ok=True)
        app_dir = _run_pyinstaller(dist_dir, work_dir)
        _copy_assets(app_dir, model_dir)

        folder_mb = _dir_size_mb(app_dir)
        print(f"[done] 绿色目录: {app_dir}（{folder_mb:.1f} MB）")

        if not args.no_zip:
            if args.zip_name:
                zip_name = args.zip_name
            elif platform.system() == "Windows":
                zip_name = "ExcelTranslator-win-x64.zip"
            else:
                zip_name = f"ExcelTranslator-{sys.platform}-{platform.machine()}.zip"
            zip_path = _make_zip(dist_dir, app_dir, zip_name)
            print(f"[done] 压缩包: {zip_path}（{zip_path.stat().st_size / (1024 * 1024):.1f} MB）")
    except subprocess.CalledProcessError as exc:
        print(f"[错误] 子进程执行失败（退出码 {exc.returncode}）。", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
