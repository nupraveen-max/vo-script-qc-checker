# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller GUI Spec for VO Script QC Checker (Windows --onedir, console=False).
Bundles vo_checker.py, faster-whisper (including Silero VAD ONNX assets), ctranslate2,
av (PyAV FFmpeg DLLs), onnxruntime, pywebview (WebView2 / pythonnet / clr_loader),
Microsoft Visual C++ runtime DLLs, and any pre-downloaded offline models (models/base.en).
"""

import os
import sys
from pathlib import Path
from PyInstaller.utils.hooks import collect_all, collect_submodules

SPEC_DIR = Path(SPECPATH).resolve()
ROOT_DIR = SPEC_DIR.parent
ICON_PATH = SPEC_DIR / "app_icon.ico"

datas = []
binaries = []
hiddenimports = [
    "faster_whisper",
    "ctranslate2",
    "av",
    "onnxruntime",
    "tokenizers",
    "huggingface_hub",
    "tqdm",
    "tqdm.auto",
    "webview",
    "webview.platforms.edgechromium",
    "webview.platforms.winforms",
    "clr",
    "clr_loader",
    "pythonnet",
    "cffi",
    "_cffi_backend",
]

# Collect full package data, native DLLs, and submodules for critical runtime dependencies
for pkg in (
    "faster_whisper",
    "ctranslate2",
    "av",
    "onnxruntime",
    "tokenizers",
    "huggingface_hub",
    "tqdm",
    "webview",
    "clr_loader",
    "pythonnet",
):
    try:
        pkg_datas, pkg_bins, pkg_hidden = collect_all(pkg)
        datas += pkg_datas
        binaries += pkg_bins
        hiddenimports += pkg_hidden
    except Exception:
        pass

for sub_pkg in ("webview", "faster_whisper", "av"):
    try:
        hiddenimports += collect_submodules(sub_pkg)
    except Exception:
        pass

# Bundle pre-downloaded offline Whisper models (e.g., models/base.en) into sys._MEIPASS/models/
models_dir = ROOT_DIR / "models"
if models_dir.is_dir():
    for file_path in sorted(models_dir.rglob("*")):
        if file_path.is_file():
            rel_parent = file_path.relative_to(ROOT_DIR).parent.as_posix()
            datas.append((str(file_path), rel_parent))

# Bundle Microsoft Visual C++ Redistributable DLLs so clean Windows PCs load ctranslate2/onnxruntime reliably
msvc_search_dirs = [
    Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32",
    Path(sys.base_prefix),
    Path(sys.exec_prefix),
]
for dll_name in ("vcruntime140.dll", "vcruntime140_1.dll", "msvcp140.dll"):
    for search_dir in msvc_search_dirs:
        candidate = search_dir / dll_name
        if candidate.is_file():
            binaries.append((str(candidate), "."))
            break

a = Analysis(
    [str(ROOT_DIR / "vo_checker.py")],
    pathex=[str(ROOT_DIR)],
    binaries=binaries,
    datas=datas,
    hiddenimports=sorted(set(hiddenimports)),
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "tkinter",
        "matplotlib",
        "scipy",
        "pandas",
        "pytest",
        "IPython",
        "jupyter",
    ],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="VO Script QC Checker",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,  # Keep native DLLs unmodified to prevent antivirus false positives & load issues
    console=False,  # Pure Windows GUI app — zero black Command Prompt window
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(ICON_PATH) if ICON_PATH.exists() else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="VO Script QC Checker",
)
