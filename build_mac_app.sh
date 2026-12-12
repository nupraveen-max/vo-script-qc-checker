#!/usr/bin/env bash
# ==============================================================================
# Build "VO Script QC Checker.app" macOS Application Bundle
# Universal (Apple Silicon + Intel) double-clickable .app bundle.
# Usage: ./build_mac_app.sh [output_directory]
# ==============================================================================
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
OUT_DIR="${1:-${SCRIPT_DIR}/dist}"
APP_NAME="VO Script QC Checker"
APP_DIR="${OUT_DIR}/${APP_NAME}.app"
CONTENTS_DIR="${APP_DIR}/Contents"
MACOS_DIR="${CONTENTS_DIR}/MacOS"
RESOURCES_DIR="${CONTENTS_DIR}/Resources"

echo "Building ${APP_NAME}.app in ${OUT_DIR}..."

rm -rf "${APP_DIR}"
mkdir -p "${MACOS_DIR}" "${RESOURCES_DIR}"

# 1. Copy core files into Contents/Resources
cp "${SCRIPT_DIR}/vo_checker.py" "${RESOURCES_DIR}/vo_checker.py"
cp "${SCRIPT_DIR}/Start_Mac.command" "${RESOURCES_DIR}/Start_Mac.command"
chmod +x "${RESOURCES_DIR}/Start_Mac.command"
chmod +x "${RESOURCES_DIR}/vo_checker.py"

# 2. Write universal macOS .app executable (opens Terminal running Start_Mac.command)
cat <<'EOF' > "${MACOS_DIR}/VO_Script_QC_Launcher"
#!/usr/bin/env bash
set -euo pipefail

BIN_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_BUNDLE="$(cd "${BIN_DIR}/../.." && pwd)"
RESOURCES_DIR="$(cd "${BIN_DIR}/../Resources" && pwd)"
START_SCRIPT="${RESOURCES_DIR}/Start_Mac.command"

# Remove quarantine attributes on the bundle if possible
xattr -dr com.apple.quarantine "${APP_BUNDLE}" 2>/dev/null || true
chmod +x "${START_SCRIPT}" 2>/dev/null || true

# Open in Terminal so the user sees live first-run setup & model download progress
open -a Terminal "${START_SCRIPT}"
EOF
chmod +x "${MACOS_DIR}/VO_Script_QC_Launcher"

# 3. Generate a crisp AppIcon.icns using pure Python stdlib PNG-in-ICNS (ic09 512x512 + ic08 256x256)
ICON_ENTRY=""
if command -v python3 >/dev/null 2>&1; then
  if python3 - "${RESOURCES_DIR}/AppIcon.icns" <<'PYEOF'
import math, struct, sys, zlib

out_path = sys.argv[1]

def png_chunk(chunk_type, data):
    return (
        struct.pack(">I", len(data))
        + chunk_type
        + data
        + struct.pack(">I", zlib.crc32(chunk_type + data) & 0xFFFFFFFF)
    )

def render_icon_png(size):
    scale = size / 512.0
    r_corner = 112.0 * scale
    half = (size - 1) / 2.0
    box = 220.0 * scale
    bars = [
        (128 * scale, 160 * scale, 190 * scale, 322 * scale),
        (184 * scale, 216 * scale, 130 * scale, 382 * scale),
        (240 * scale, 272 * scale, 100 * scale, 412 * scale),
        (296 * scale, 328 * scale, 145 * scale, 367 * scale),
        (352 * scale, 384 * scale, 200 * scale, 312 * scale),
    ]
    rows = []
    for y in range(size):
        row = bytearray([0])
        ty = y / (size - 1)
        for x in range(size):
            tx = x / (size - 1)
            dx = max(0.0, abs(x - half) - (box - r_corner))
            dy = max(0.0, abs(y - half) - (box - r_corner))
            dist = math.hypot(dx, dy) - r_corner
            if dist > 1.0:
                row.extend((0, 0, 0, 0))
                continue
            alpha = 255 if dist <= 0.0 else int(max(0.0, 1.0 - dist) * 255)
            r = int(37 + (79 - 37) * (0.5 * tx + 0.5 * ty))
            g = int(99 + (70 - 99) * (0.5 * tx + 0.5 * ty))
            b = int(235 + (229 - 235) * (0.5 * tx + 0.5 * ty))

            in_bar = False
            for bx1, bx2, by1, by2 in bars:
                if bx1 <= x <= bx2 and by1 <= y <= by2:
                    cx = (bx1 + bx2) / 2.0
                    rad = (bx2 - bx1) / 2.0
                    if y < by1 + rad:
                        in_bar = math.hypot(x - cx, y - (by1 + rad)) <= rad
                    elif y > by2 - rad:
                        in_bar = math.hypot(x - cx, y - (by2 - rad)) <= rad
                    else:
                        in_bar = True
                    if in_bar:
                        break
            if in_bar:
                row.extend((255, 255, 255, alpha))
            else:
                row.extend((r, g, b, alpha))
        rows.append(bytes(row))
    ihdr = struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + png_chunk(b"IHDR", ihdr)
        + png_chunk(b"IDAT", zlib.compress(b"".join(rows), 6))
        + png_chunk(b"IEND", b"")
    )

chunks = b""
for ostype, sz in ((b"ic09", 512), (b"ic08", 256)):
    png_bytes = render_icon_png(sz)
    chunks += ostype + struct.pack(">I", 8 + len(png_bytes)) + png_bytes

icns_bytes = b"icns" + struct.pack(">I", 8 + len(chunks)) + chunks
with open(out_path, "wb") as f:
    f.write(icns_bytes)
PYEOF
  then
    ICON_ENTRY="  <key>CFBundleIconFile</key>
  <string>AppIcon</string>"
  fi
fi

# 4. Write Info.plist
cat <<EOF > "${CONTENTS_DIR}/Info.plist"
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleName</key>
  <string>${APP_NAME}</string>
  <key>CFBundleDisplayName</key>
  <string>${APP_NAME}</string>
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
${ICON_ENTRY}
</dict>
</plist>
EOF

echo "Successfully built: ${APP_DIR}"
