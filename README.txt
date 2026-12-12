========================================================================
  VO Script QC Checker — End-User & Distribution Guide
========================================================================

VO Script QC Checker compares voiceover (VO) audio/video recordings against
e-learning scripts (.docx, .txt, or pasted text) completely offline using
faster-whisper on CPU.

No manual Python, FFmpeg, or pip installation is required for teammates.

------------------------------------------------------------------------
FOR MACOS USERS (Apple Silicon & Intel)
------------------------------------------------------------------------
1. Unzip VO-Script-QC-macOS.zip.
2. Double-click "VO Script QC Checker.app" (or fallback "Start_Mac.command").
   - If macOS shows a Gatekeeper warning the first time:
     Right-click the app -> Open -> Open.
3. On the first run, Terminal shows live progress while it automatically
   provisions a local Python 3.11 environment (.venv) and installs
   faster-whisper and pywebview (~1-2 minutes, one-time only).
4. VO Script QC Checker opens in a standalone native desktop window.
   Closing the window shuts down the local server cleanly.

------------------------------------------------------------------------
FOR WINDOWS USERS (Windows 10 / 11)
------------------------------------------------------------------------
1. Right-click VO-Script-QC-Windows.zip -> "Extract All...".
2. Open the extracted folder and double-click "Start_Windows.bat".
   - If Windows SmartScreen appears: click "More info" -> "Run anyway".
3. On the first run, the launcher automatically checks for Python (or
   downloads portable Python 3.11 into a local ".venv" folder) and
   installs faster-whisper and pywebview (~1-2 minutes, one-time only).
4. VO Script QC Checker opens in a standalone native desktop window.
   Closing the window shuts down the local server cleanly.

------------------------------------------------------------------------
USING THE APP
------------------------------------------------------------------------
1. Script Input:
   - Drop a Word (.docx) e-learning script, a .txt file, or paste text.
   - For .docx templates, only the "Script" column dialogue rows are
     extracted; top metadata tables, voice-actor notes, other columns
     (#, VSB row, Target, Notes), and section banners (HOOK, SCREENCAST,
     INTRO, OUTRO, SUMMARY) are skipped automatically.
   - Expand "Preview extracted script text" to review the exact words
     and word count.
2. VO Recording & Model:
   - Drop .wav, .mp3, .m4a, .aac, .flac, .mp4, or .mov files.
   - Select a Whisper model (medium.en recommended; base.en for fastest
     checks; small.en; large-v3). First use of a model downloads and
     caches it locally; subsequent checks run offline and reuse the
     in-memory cached model.
3. Review & Export:
   - Inspect color-coded CHANGED, MISSED, and EXTRA mismatches with
     clickable [MM:SS.s] audio timestamps.
   - Click "Export HTML Report" to download a shareable standalone report.

------------------------------------------------------------------------
FOR MAINTAINERS: BUILDING RELEASE ZIPS
------------------------------------------------------------------------
Run:
    python3 build_release.py

This generates:
    dist/VO-Script-QC-macOS.zip
    dist/VO-Script-QC-Windows.zip
