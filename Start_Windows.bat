@echo off
setlocal EnableExtensions EnableDelayedExpansion
chcp 65001 >nul 2>&1
title VO Script QC Checker

set "SCRIPT_DIR=%~dp0"
set "VENV_DIR=%SCRIPT_DIR%.venv"
set "APP_PY=%SCRIPT_DIR%vo_checker.py"
set "HF_HUB_DISABLE_SYMLINKS_WARNING=1"
set "PYTHONUNBUFFERED=1"

echo ============================================================
echo    VO Script QC Checker - Windows Launcher
echo ============================================================
echo.

if not exist "%APP_PY%" (
    echo [ERROR] Could not find vo_checker.py next to Start_Windows.bat.
    echo Please extract the entire ZIP archive before running.
    echo.
    pause
    exit /b 1
)

rem ---------------------------------------------------------------------------
rem Detect an already-initialized local Python environment (.venv)
rem Supports both standard venv (.venv\Scripts\python.exe) and
rem portable embedded Python (.venv\python.exe).
rem ---------------------------------------------------------------------------
set "PY_EXE="
if exist "%VENV_DIR%\Scripts\python.exe" (
    "%VENV_DIR%\Scripts\python.exe" -c "import faster_whisper, webview" >nul 2>&1
    if !errorlevel! equ 0 set "PY_EXE=%VENV_DIR%\Scripts\python.exe"
)
if not defined PY_EXE (
    if exist "%VENV_DIR%\python.exe" (
        "%VENV_DIR%\python.exe" -c "import faster_whisper, webview" >nul 2>&1
        if !errorlevel! equ 0 set "PY_EXE=%VENV_DIR%\python.exe"
    )
)

if defined PY_EXE goto :LAUNCH

echo First-time setup or dependency update detected.
echo This one-time setup installs a local Python environment, faster-whisper,
echo and pywebview inside the ".venv" folder. After setup completes, the app
echo opens in a dedicated desktop window offline.
echo.

rem If .venv Python already exists (e.g. upgrading to add pywebview), reuse it directly
if exist "%VENV_DIR%\Scripts\python.exe" (
    set "PY_EXE=%VENV_DIR%\Scripts\python.exe"
    goto :INSTALL_DEPS
)
if exist "%VENV_DIR%\python.exe" (
    set "PY_EXE=%VENV_DIR%\python.exe"
    goto :INSTALL_DEPS
)

rem ---------------------------------------------------------------------------
rem Step 1/4: Check for an existing compatible Python 3.9 - 3.12 on Windows
rem ---------------------------------------------------------------------------
echo [1/4] Checking for compatible Python (3.9 - 3.12)...
set "SYS_PY="

for %%V in (3.11 3.12 3.10 3.9) do (
    if not defined SYS_PY (
        py -%%V -c "import sys; assert (3,9) <= sys.version_info[:2] <= (3,12)" >nul 2>&1
        if !errorlevel! equ 0 (
            for /f "delims=" %%P in ('py -%%V -c "import sys; print(sys.executable)" 2^>nul') do set "SYS_PY=%%P"
        )
    )
)

if not defined SYS_PY (
    for /f "delims=" %%P in ('where python 2^>nul') do (
        if not defined SYS_PY (
            echo "%%P" | findstr /i "WindowsApps" >nul 2>&1
            if !errorlevel! neq 0 (
                "%%P" -c "import sys; assert (3,9) <= sys.version_info[:2] <= (3,12)" >nul 2>&1
                if !errorlevel! equ 0 set "SYS_PY=%%P"
            )
        )
    )
)

if defined SYS_PY (
    echo       Found system Python: !SYS_PY!
    echo.
    echo [2/4] Creating local virtual environment ^(.venv^)...
    "!SYS_PY!" -m venv "%VENV_DIR%"
    if !errorlevel! neq 0 (
        echo       Standard venv creation failed; switching to portable Python...
        set "SYS_PY="
        rmdir /s /q "%VENV_DIR%" >nul 2>&1
    ) else (
        set "PY_EXE=%VENV_DIR%\Scripts\python.exe"
    )
)

if not defined SYS_PY (
    echo       No compatible system Python found.
    echo.
    echo [2/4] Downloading portable Python 3.11.9 ^(no admin rights needed^)...
    if exist "%VENV_DIR%" rmdir /s /q "%VENV_DIR%" >nul 2>&1
    mkdir "%VENV_DIR%"

    set "EMBED_URL=https://www.python.org/ftp/python/3.11.9/python-3.11.9-embed-amd64.zip"
    set "EMBED_ZIP=%VENV_DIR%\python-embed.zip"

    where curl.exe >nul 2>&1
    if !errorlevel! equ 0 (
        curl.exe -fL --progress-bar "!EMBED_URL!" -o "!EMBED_ZIP!"
    ) else (
        powershell -NoProfile -ExecutionPolicy Bypass -Command "Invoke-WebRequest -Uri '!EMBED_URL!' -OutFile '!EMBED_ZIP!'"
    )
    if not exist "!EMBED_ZIP!" (
        echo [ERROR] Failed to download portable Python. Check your internet connection.
        pause
        exit /b 1
    )

    echo       Extracting portable Python into .venv...
    powershell -NoProfile -ExecutionPolicy Bypass -Command "Expand-Archive -Path '!EMBED_ZIP!' -DestinationPath '%VENV_DIR%' -Force"
    if !errorlevel! neq 0 (
        echo [ERROR] Failed to extract portable Python archive.
        pause
        exit /b 1
    )
    del /f /q "!EMBED_ZIP!" >nul 2>&1

    rem Enable site-packages in embedded Python ._pth file
    (
        echo python311.zip
        echo .
        echo Lib\site-packages
        echo import site
    ) > "%VENV_DIR%\python311._pth"

    echo       Bootstrapping pip inside portable Python...
    set "GET_PIP=%VENV_DIR%\get-pip.py"
    where curl.exe >nul 2>&1
    if !errorlevel! equ 0 (
        curl.exe -fL --progress-bar "https://bootstrap.pypa.io/get-pip.py" -o "!GET_PIP!"
    ) else (
        powershell -NoProfile -ExecutionPolicy Bypass -Command "Invoke-WebRequest -Uri 'https://bootstrap.pypa.io/get-pip.py' -OutFile '!GET_PIP!'"
    )
    if not exist "!GET_PIP!" (
        echo [ERROR] Failed to download get-pip.py.
        pause
        exit /b 1
    )

    "%VENV_DIR%\python.exe" "!GET_PIP!" --no-warn-script-location
    if !errorlevel! neq 0 (
        echo [ERROR] Failed to initialize pip in portable Python.
        pause
        exit /b 1
    )
    del /f /q "!GET_PIP!" >nul 2>&1
    set "PY_EXE=%VENV_DIR%\python.exe"
)

:INSTALL_DEPS
rem ---------------------------------------------------------------------------
rem Step 3/4: Install faster-whisper and pywebview locally into .venv
rem ---------------------------------------------------------------------------
echo.
echo [3/4] Installing faster-whisper ^& pywebview ^(one-time download, ~1-2 minutes^)...
"%PY_EXE%" -m pip install --upgrade pip --no-warn-script-location
"%PY_EXE%" -m pip install --no-warn-script-location faster-whisper pywebview
if !errorlevel! neq 0 (
    echo.
    echo [ERROR] Failed to install faster-whisper / pywebview.
    echo Please verify your internet connection and run Start_Windows.bat again.
    pause
    exit /b 1
)

echo.
echo Setup complete!
echo.

:LAUNCH
echo [4/4] Starting VO Script QC Checker...
echo Opening the standalone VO Script QC Checker desktop window.
echo Close the app window when finished to exit cleanly.
echo.

"%PY_EXE%" "%APP_PY%"
set "RUN_ERR=%errorlevel%"
if not "%RUN_ERR%"=="0" (
    echo.
    echo VO Script QC Checker exited with code %RUN_ERR%.
    pause
)
exit /b %RUN_ERR%
