#!/usr/bin/env python3
"""
build_release.py — Release Packager for VO Script QC Checker
============================================================
Builds two clean, ready-to-share ZIP archives in ./dist/:
  - VO-Script-QC-macOS.zip   (Apple Silicon & Intel: .app bundle + Start_Mac.command fallback)
  - VO-Script-QC-Windows.zip (Windows 10/11: Start_Windows.bat with auto portable Python)

Preserves Unix executable permissions inside the macOS ZIP and guarantees Windows CRLF
line endings for .bat and README.txt inside the Windows ZIP.
"""

from __future__ import annotations

import os
import platform
import shutil
import stat
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent
DIST_DIR = ROOT_DIR / "dist"
APP_BUNDLE_NAME = "VO Script QC Checker.app"

MAC_README = """========================================================================
  VO Script QC Checker — Quick Start Guide (macOS: Apple Silicon & Intel)
========================================================================

NO MANUAL SETUP REQUIRED
You do NOT need to install Python, FFmpeg, or any developer tools.

HOW TO LAUNCH
-------------
1. Unzip VO-Script-QC-macOS.zip (double-click the ZIP file).
2. Move the unzipped folder out of Downloads if you like (e.g., Desktop or Applications).
3. Double-click "VO Script QC Checker.app".
   - If macOS shows a security popup on first launch:
     Right-click (or Control-click) "VO Script QC Checker.app" -> click "Open" -> click "Open".
   - Fallback option: You can also double-click "Start_Mac.command" (or right-click -> Open).

FIRST RUN (ONE-TIME SETUP, ~1-2 MINUTES)
----------------------------------------
A Terminal window will open and show live progress while it automatically:
  1. Sets up a local Python 3.11 environment inside a hidden ".venv" folder.
  2. Installs faster-whisper and pywebview for offline transcription & native desktop UI.
  3. Opens VO Script QC Checker in a dedicated standalone desktop window.

Note: The very first time you run a QC check with a Whisper model (e.g., medium.en),
the model (~1.5 GB) will download once and stay cached locally on your Mac.
After that, everything runs 100% offline!

HOW TO USE
----------
1. Drop your .docx (or .txt) e-learning script into Step 1 — or click "Paste Text".
   - The app automatically extracts ONLY the "Script" column and skips metadata tables,
     voice-actor notes, other columns, and section banners (HOOK, SCREENCAST, INTRO, etc.).
   - Expand "Preview extracted script text" to inspect the exact words & word count.
2. Drop your VO audio/video file (.wav, .mp3, .m4a, .aac, .flac, .mp4, .mov) into Step 2.
3. Choose a Whisper model (medium.en is recommended) and click "Run QC Check".
4. Review 3-tier color-coded mismatches with [MM:SS.s] timestamps:
   - BOLD RED: Critical real word mistakes & missed words.
   - GREEN/BLUE: Extra unscripted spoken words.
   - MUTED AMBER/GRAY: Minor phonetic/acronym variants (toggleable).
   - Harmless spacing, CamelCase, and number formatting differences are auto-ignored.
   - Click any [MM:SS.s] timestamp to jump the built-in audio player right to that spot!
   - Click "Export HTML Report" to save a shareable report.
5. When finished, simply close the VO Script QC Checker desktop window to exit cleanly.
"""

WIN_README = """========================================================================
  VO Script QC Checker — Quick Start Guide (Windows 10 / 11)
========================================================================

NO MANUAL SETUP REQUIRED
You do NOT need to install Python, FFmpeg, or any admin-level software.

HOW TO LAUNCH
-------------
1. Right-click "VO-Script-QC-Windows.zip" and choose "Extract All...".
   (Important: Do NOT run directly from inside the zipped folder.)
2. Open the extracted folder and double-click "Start_Windows.bat".
   - If Windows Defender SmartScreen appears on first launch:
     Click "More info" -> "Run anyway".

FIRST RUN (ONE-TIME SETUP, ~1-2 MINUTES)
----------------------------------------
A window will open and show live progress while it automatically:
  1. Checks for Python (and if missing, downloads portable Python 3.11 into ".venv").
  2. Installs faster-whisper and pywebview locally inside ".venv".
  3. Opens VO Script QC Checker in a dedicated standalone desktop window.

Note: The very first time you run a QC check with a Whisper model (e.g., medium.en),
the model (~1.5 GB) will download once and stay cached locally on your PC.
After that, everything runs 100% offline!

HOW TO USE
----------
1. Drop your .docx (or .txt) e-learning script into Step 1 — or click "Paste Text".
   - The app automatically extracts ONLY the "Script" column and skips metadata tables,
     voice-actor notes, other columns, and section banners (HOOK, SCREENCAST, INTRO, etc.).
   - Expand "Preview extracted script text" to inspect the exact words & word count.
2. Drop your VO audio/video file (.wav, .mp3, .m4a, .aac, .flac, .mp4, .mov) into Step 2.
3. Choose a Whisper model (medium.en is recommended) and click "Run QC Check".
4. Review 3-tier color-coded mismatches with [MM:SS.s] timestamps:
   - BOLD RED: Critical real word mistakes & missed words.
   - GREEN/BLUE: Extra unscripted spoken words.
   - MUTED AMBER/GRAY: Minor phonetic/acronym variants (toggleable).
   - Harmless spacing, CamelCase, and number formatting differences are auto-ignored.
   - Click any [MM:SS.s] timestamp to jump the built-in audio player right to that spot!
   - Click "Export HTML Report" to save a shareable report.
5. When finished, simply close the VO Script QC Checker desktop window to exit cleanly.
"""


def _write_zip_bytes(
    zf: zipfile.ZipFile,
    arcname: str,
    data: bytes,
    executable: bool = False,
) -> None:
    info = zipfile.ZipInfo(arcname)
    info.compress_type = zipfile.ZIP_DEFLATED
    info.create_system = 3  # Unix permissions respected by macOS Archive Utility & unzip
    mode = 0o100755 if executable else 0o100644
    info.external_attr = (mode & 0xFFFF) << 16
    zf.writestr(info, data)


def _to_lf(text: str) -> bytes:
    return text.replace("\r\n", "\n").replace("\r", "\n").encode("utf-8")


def _to_crlf(text: str) -> bytes:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    return normalized.replace("\n", "\r\n").encode("utf-8")


def _build_mac_app_bundle(staging_dir: Path) -> Path:
    """Build VO Script QC Checker.app using build_mac_app.sh when on Unix/macOS, else pure Python."""
    build_sh = ROOT_DIR / "build_mac_app.sh"
    if platform.system() != "Windows" and build_sh.exists():
        os.chmod(build_sh, os.stat(build_sh).st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
        subprocess.run(
            ["bash", str(build_sh), str(staging_dir)],
            check=True,
        )
        return staging_dir / APP_BUNDLE_NAME

    # Cross-platform fallback if packaging on Windows
    app_dir = staging_dir / APP_BUNDLE_NAME
    macos_dir = app_dir / "Contents" / "MacOS"
    res_dir = app_dir / "Contents" / "Resources"
    macos_dir.mkdir(parents=True, exist_ok=True)
    res_dir.mkdir(parents=True, exist_ok=True)

    shutil.copy2(ROOT_DIR / "vo_checker.py", res_dir / "vo_checker.py")
    shutil.copy2(ROOT_DIR / "Start_Mac.command", res_dir / "Start_Mac.command")

    launcher_script = (
        "#!/usr/bin/env bash\n"
        "set -euo pipefail\n"
        'BIN_DIR="$(cd "$(dirname "$0")" && pwd)"\n'
        'APP_BUNDLE="$(cd "${BIN_DIR}/../.." && pwd)"\n'
        'RESOURCES_DIR="$(cd "${BIN_DIR}/../Resources" && pwd)"\n'
        'START_SCRIPT="${RESOURCES_DIR}/Start_Mac.command"\n'
        'xattr -dr com.apple.quarantine "${APP_BUNDLE}" 2>/dev/null || true\n'
        'chmod +x "${START_SCRIPT}" 2>/dev/null || true\n'
        'open -a Terminal "${START_SCRIPT}"\n'
    )
    (macos_dir / "VO_Script_QC_Launcher").write_bytes(_to_lf(launcher_script))

    info_plist = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleName</key>
  <string>VO Script QC Checker</string>
  <key>CFBundleDisplayName</key>
  <string>VO Script QC Checker</string>
  <key>CFBundleIdentifier</key>
  <string>com.voscriptqc.checker</string>
  <key>CFBundleVersion</key>
  <string>1.0.1</string>
  <key>CFBundleShortVersionString</key>
  <string>1.0.1</string>
  <key>CFBundlePackageType</key>
  <string>APPL</string>
  <key>CFBundleExecutable</key>
  <string>VO_Script_QC_Launcher</string>
  <key>LSMinimumSystemVersion</key>
  <string>11.0</string>
  <key>NSHighResolutionCapable</key>
  <true/>
</dict>
</plist>
"""
    (app_dir / "Contents" / "Info.plist").write_bytes(_to_lf(info_plist))
    return app_dir


def build_macos_zip(out_dir: Path) -> Path:
    zip_path = out_dir / "VO-Script-QC-macOS.zip"
    top = "VO-Script-QC-macOS"

    with tempfile.TemporaryDirectory(prefix="vo_qc_mac_stage_") as tmp:
        stage_dir = Path(tmp)
        app_dir = _build_mac_app_bundle(stage_dir)

        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            # 1. Add the entire .app bundle with proper executable bits
            for file_path in sorted(app_dir.rglob("*")):
                if file_path.is_dir():
                    continue
                rel = file_path.relative_to(stage_dir).as_posix()
                is_exec = (
                    file_path.parent.name == "MacOS"
                    or file_path.suffix in (".command", ".sh", ".py")
                )
                data = file_path.read_bytes()
                if file_path.suffix in (".command", ".sh", ".py", ".plist") or file_path.parent.name == "MacOS":
                    data = data.replace(b"\r\n", b"\n")
                _write_zip_bytes(zf, f"{top}/{rel}", data, executable=is_exec)

            # 2. Add top-level Start_Mac.command fallback + vo_checker.py + README.txt
            _write_zip_bytes(
                zf,
                f"{top}/Start_Mac.command",
                _to_lf((ROOT_DIR / "Start_Mac.command").read_text(encoding="utf-8")),
                executable=True,
            )
            _write_zip_bytes(
                zf,
                f"{top}/vo_checker.py",
                _to_lf((ROOT_DIR / "vo_checker.py").read_text(encoding="utf-8")),
                executable=True,
            )
            _write_zip_bytes(
                zf,
                f"{top}/README.txt",
                _to_lf(MAC_README),
                executable=False,
            )

    return zip_path


def build_windows_zip(out_dir: Path) -> Path:
    zip_path = out_dir / "VO-Script-QC-Windows.zip"
    top = "VO-Script-QC-Windows"

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        _write_zip_bytes(
            zf,
            f"{top}/Start_Windows.bat",
            _to_crlf((ROOT_DIR / "Start_Windows.bat").read_text(encoding="utf-8")),
            executable=False,
        )
        _write_zip_bytes(
            zf,
            f"{top}/vo_checker.py",
            _to_lf((ROOT_DIR / "vo_checker.py").read_text(encoding="utf-8")),
            executable=False,
        )
        _write_zip_bytes(
            zf,
            f"{top}/README.txt",
            _to_crlf(WIN_README),
            executable=False,
        )

    return zip_path


def main() -> int:
    required = ["vo_checker.py", "Start_Mac.command", "Start_Windows.bat"]
    missing = [name for name in required if not (ROOT_DIR / name).exists()]
    if missing:
        print(f"ERROR: Missing required source files: {', '.join(missing)}", file=sys.stderr)
        return 1

    DIST_DIR.mkdir(parents=True, exist_ok=True)

    mac_zip = build_macos_zip(DIST_DIR)
    win_zip = build_windows_zip(DIST_DIR)

    print("")
    print("Release packages created successfully:")
    print(f"  - {mac_zip} ({mac_zip.stat().st_size / 1024:.1f} KB)")
    print(f"  - {win_zip} ({win_zip.stat().st_size / 1024:.1f} KB)")
    print("")
    print("Both ZIP files are ready to share via Google Drive or Slack.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
