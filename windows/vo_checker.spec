# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller GUI Spec for VO Script QC Checker (Windows --onedir, console=False).
Bundles vo_checker.py, faster-whisper (including Silero VAD ONNX assets), ctranslate2,
av (PyAV FFmpeg DLLs), onnxruntime, pywebview (WebView2 / pythonnet / clr_loader),
and all native runtime DLLs so teammates get a zero-console native desktop app.
"""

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
        # Optional platform-specific package fallback
        pass

for sub_pkg in ("webview", "faster_whisper", "av"):
    try:
        hiddenimports += collect_submodules(sub_pkg)
    except Exception:
        pass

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
