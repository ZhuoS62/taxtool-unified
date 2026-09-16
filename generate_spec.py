#!/usr/bin/env python3
"""生成 PyInstaller onedir 配置。

只打包 Excel 模板，不再内置 Tesseract：打包版识别一律走云端（C 方案），
本机 OCR 只在开发机上留着跑旧版式截图。
"""

import shutil
import subprocess
import sys
from pathlib import Path


BASE = Path(__file__).resolve().parent


def _binaries(base: Path) -> str:
    """故意返回空: 识别走云端,不再把 Tesseract-OCR 及其 DLL 打进包里。
    以前这里若目录不存在会静默生成一个没有识别能力的包,现在不再有这个坑。"""
    return "[]"


def _datas(base: Path) -> str:
    items = []
    template = base / "袋鼠报税通用模板.xlsx"
    if template.exists():
        items.append(repr((str(template), ".")))
    return "[\n        " + ",\n        ".join(items) + "\n    ]" if items else "[]"


def render_spec(base: Path, entry: str = "gui.py", name: str = "袋鼠报税-小卓版",
                console: bool = False) -> str:
    """entry/name/console 可換,好讓同一套配置也能打包資料夾監聽器（無視窗）。"""
    spec = """# -*- mode: python ; coding: utf-8 -*-
a = Analysis(
    [ENTRY_PLACEHOLDER],
    pathex=[],
    binaries=BINARIES_PLACEHOLDER,
    datas=DATAS_PLACEHOLDER,
    hiddenimports=['PIL', 'PIL.Image', 'PIL.ImageOps', 'openpyxl', 'pytesseract',
                   'report_tax'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['torch', 'pandas', 'scipy', 'sympy', 'matplotlib', 'numpy'],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name=NAME_PLACEHOLDER,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=CONSOLE_PLACEHOLDER,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name=NAME_PLACEHOLDER,
)
"""
    return (spec
            .replace("BINARIES_PLACEHOLDER", _binaries(base))
            .replace("DATAS_PLACEHOLDER", _datas(base))
            .replace("ENTRY_PLACEHOLDER", repr(entry))
            .replace("NAME_PLACEHOLDER", repr(name))
            .replace("CONSOLE_PLACEHOLDER", "True" if console else "False"))


def main() -> int:
    targets = [
        (BASE / "袋鼠报税.spec", dict(entry="gui.py", name="袋鼠报税-小卓版", console=False)),
        (BASE / "袋鼠报税-监听.spec", dict(entry="watch_folder.py", name="袋鼠报税-监听", console=True)),
    ]
    for spec_path, options in targets:
        spec_path.write_text(render_spec(BASE, **options), encoding="utf-8")
        print(f"已生成: {spec_path}")

    if "--build" not in sys.argv:
        return 0

    for directory in (BASE / "build", BASE / "dist"):
        if directory.exists():
            shutil.rmtree(directory)

    for spec_path, _options in targets:
        result = subprocess.run(
            [sys.executable, "-m", "PyInstaller", "--clean", "--noconfirm", str(spec_path)],
            cwd=BASE,
        )
        if result.returncode != 0:
            print(f"[FAIL] PyInstaller error: {spec_path.name}")
            return result.returncode

    print("\n============================================")
    print("  DONE! dist\\袋鼠报税-小卓版\\袋鼠报税-小卓版.exe        (圖形介面)")
    print("        dist\\袋鼠报税-监听\\袋鼠报税-监听.exe           (無人值守監聽)")
    print("  Copy both dist folders")
    print("============================================")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
