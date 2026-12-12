#!/usr/bin/env bash
# ==============================================================================
# VO Script QC Checker — macOS Zero-Setup Launcher (Apple Silicon & Intel)
# Double-click this file (or VO Script QC Checker.app) to run offline.
# ==============================================================================
set -euo pipefail

# Ensure standard paths are available when launched from Finder / .app bundle
export PATH="/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin:${PATH:-}"
export HF_HUB_DISABLE_SYMLINKS_WARNING=1
export PYTHONUNBUFFERED=1

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"

# Colors for readable Terminal progress output
BOLD='\033[1m'
BLUE='\033[0;34m'
GREEN='\033[0;32m'
YELLOW='\033[0;33m'
RED='\033[0;31m'
NC='\033[0m'

on_error() {
  local exit_code=$?
  echo ""
  echo -e "${RED}${BOLD}Setup or launch encountered an error (exit code: ${exit_code}).${NC}"
  echo "If this was your first run, please verify you have an internet connection"
  echo "so Python and faster-whisper can be downloaded once, then try again."
  echo ""
  read -r -p "Press Enter to close this window..."
  exit "$exit_code"
}
trap on_error ERR

clear || true
echo -e "${BLUE}${BOLD}============================================================${NC}"
echo -e "${BLUE}${BOLD}   VO Script QC Checker — macOS Launcher${NC}"
echo -e "${BLUE}${BOLD}============================================================${NC}"
echo ""

# Locate vo_checker.py (next to this script or inside .app Resources)
if [ -f "${SCRIPT_DIR}/vo_checker.py" ]; then
  APP_PY="${SCRIPT_DIR}/vo_checker.py"
elif [ -f "${SCRIPT_DIR}/../Resources/vo_checker.py" ]; then
  APP_PY="$(cd "${SCRIPT_DIR}/../Resources" && pwd)/vo_checker.py"
else
  echo -e "${RED}ERROR: Could not find vo_checker.py alongside Start_Mac.command.${NC}"
  exit 1
fi

# Automatically remove macOS quarantine attributes if present
xattr -dr com.apple.quarantine "${SCRIPT_DIR}" 2>/dev/null || true
if [[ "${SCRIPT_DIR}" == *.app/Contents/Resources ]]; then
  APP_BUNDLE_DIR="$(cd "${SCRIPT_DIR}/../.." && pwd)"
  xattr -dr com.apple.quarantine "${APP_BUNDLE_DIR}" 2>/dev/null || true
  PREFERRED_DATA_DIR="$(dirname "${APP_BUNDLE_DIR}")"
else
  PREFERRED_DATA_DIR="${SCRIPT_DIR}"
fi

# Choose writable location for .venv (handles macOS Gatekeeper App Translocation safely)
DATA_DIR="${PREFERRED_DATA_DIR}"
if [[ "${DATA_DIR}" == *"/AppTranslocation/"* ]] || ! (touch "${DATA_DIR}/.vo_qc_write_test" 2>/dev/null && rm -f "${DATA_DIR}/.vo_qc_write_test"); then
  DATA_DIR="${HOME}/Library/Application Support/VO-Script-QC-Checker"
  mkdir -p "${DATA_DIR}"
fi

VENV_DIR="${DATA_DIR}/.venv"
TOOLS_DIR="${DATA_DIR}/.tools"
PY_BIN="${VENV_DIR}/bin/python"

# Check whether .venv + faster-whisper + pywebview are already ready
NEED_SETUP=1
if [ -x "${PY_BIN}" ]; then
  if "${PY_BIN}" -c "import faster_whisper, webview" >/dev/null 2>&1; then
    NEED_SETUP=0
  fi
fi

if [ "${NEED_SETUP}" -eq 1 ]; then
  ARCH="$(uname -m)"
  echo -e "${YELLOW}First-time setup or dependency update detected (Mac architecture: ${ARCH}).${NC}"
  echo "This one-time setup installs a local Python environment, faster-whisper, and pywebview."
  echo "After this completes, VO Script QC Checker opens in a standalone desktop window offline."
  echo ""

  # --------------------------------------------------------------------------
  # Step 1/4: Acquire uv (fast standalone Python + package manager)
  # --------------------------------------------------------------------------
  echo -e "${BOLD}[1/4] Preparing Python installer...${NC}"
  UV_BIN=""
  if command -v uv >/dev/null 2>&1; then
    UV_BIN="$(command -v uv)"
  elif [ -x "${TOOLS_DIR}/uv" ]; then
    UV_BIN="${TOOLS_DIR}/uv"
  else
    mkdir -p "${TOOLS_DIR}"
    if [ "${ARCH}" = "arm64" ]; then
      UV_TARGET="aarch64-apple-darwin"
    else
      UV_TARGET="x86_64-apple-darwin"
    fi
    UV_URL="https://github.com/astral-sh/uv/releases/latest/download/uv-${UV_TARGET}.tar.gz"
    echo "      Downloading standalone uv (${UV_TARGET})..."
    if curl -fL --progress-bar "${UV_URL}" -o "${TOOLS_DIR}/uv.tar.gz"; then
      tar -xzf "${TOOLS_DIR}/uv.tar.gz" -C "${TOOLS_DIR}"
      # Extract binary from nested folder if present
      FOUND_UV="$(find "${TOOLS_DIR}" -maxdepth 2 -name uv -type f | head -n 1 || true)"
      if [ -n "${FOUND_UV}" ] && [ "${FOUND_UV}" != "${TOOLS_DIR}/uv" ]; then
        mv -f "${FOUND_UV}" "${TOOLS_DIR}/uv"
      fi
      chmod +x "${TOOLS_DIR}/uv" 2>/dev/null || true
      rm -f "${TOOLS_DIR}/uv.tar.gz"
      if [ -x "${TOOLS_DIR}/uv" ]; then
        UV_BIN="${TOOLS_DIR}/uv"
      fi
    else
      echo -e "${YELLOW}      Could not download uv; falling back to system python3...${NC}"
    fi
  fi

  # --------------------------------------------------------------------------
  # Step 2/4: Create local .venv with Python 3.11 (if not already created)
  # --------------------------------------------------------------------------
  echo ""
  if [ -x "${PY_BIN}" ]; then
    echo -e "${BOLD}[2/4] Reusing existing local virtual environment (.venv)...${NC}"
  else
    echo -e "${BOLD}[2/4] Creating local virtual environment (.venv)...${NC}"
    if [ -n "${UV_BIN}" ]; then
      echo "      Using uv to provision standalone Python 3.11..."
      "${UV_BIN}" venv --python 3.11 --seed "${VENV_DIR}"
    else
      # Avoid triggering macOS Xcode CLT dialog on /usr/bin/python3 stub
      SYS_PY=""
      for candidate in \
        /opt/homebrew/bin/python3.11 \
        /opt/homebrew/bin/python3.12 \
        /opt/homebrew/bin/python3 \
        /usr/local/bin/python3.11 \
        /usr/local/bin/python3.12 \
        /usr/local/bin/python3 \
        /Library/Frameworks/Python.framework/Versions/3.11/bin/python3 \
        /Library/Frameworks/Python.framework/Versions/3.12/bin/python3; do
        if [ -x "${candidate}" ]; then
          SYS_PY="${candidate}"
          break
        fi
      done
      if [ -z "${SYS_PY}" ] && xcode-select -p >/dev/null 2>&1 && [ -x /usr/bin/python3 ]; then
        SYS_PY="/usr/bin/python3"
      fi
      if [ -z "${SYS_PY}" ]; then
        echo -e "${RED}ERROR: Could not download standalone Python and no system python3 was found.${NC}"
        echo "Please check your internet connection and re-run Start_Mac.command."
        exit 1
      fi
      echo "      Using ${SYS_PY}..."
      "${SYS_PY}" -m venv "${VENV_DIR}"
    fi
  fi

  # --------------------------------------------------------------------------
  # Step 3/4: Install faster-whisper and pywebview into .venv
  # --------------------------------------------------------------------------
  echo ""
  echo -e "${BOLD}[3/4] Installing faster-whisper & pywebview (one-time download)...${NC}"
  if [ -n "${UV_BIN}" ]; then
    "${UV_BIN}" pip install --python "${PY_BIN}" faster-whisper pywebview
  else
    "${PY_BIN}" -m pip install --upgrade pip
    "${PY_BIN}" -m pip install faster-whisper pywebview
  fi

  echo ""
  echo -e "${GREEN}${BOLD}Setup complete!${NC}"
  echo ""
fi

# ----------------------------------------------------------------------------
# Step 4/4: Launch VO Script QC Checker
# ----------------------------------------------------------------------------
echo -e "${BOLD}[4/4] Launching VO Script QC Checker...${NC}"
echo "Opening the standalone VO Script QC Checker desktop window."
echo "Close the app window when finished to exit cleanly."
echo ""

"${PY_BIN}" "${APP_PY}"
