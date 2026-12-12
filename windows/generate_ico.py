#!/usr/bin/env python3
"""
Generate windows/app_icon.ico (multi-resolution blue-indigo rounded-square 'VO' icon)
using pure Python standard library (zero external dependencies).
"""

from __future__ import annotations

import math
import struct
import zlib
from pathlib import Path

OUT_ICO = Path(__file__).resolve().parent / "app_icon.ico"
SIZES = (16, 32, 48, 64, 128, 256)


def _png_chunk(chunk_type: bytes, data: bytes) -> bytes:
    return (
        struct.pack(">I", len(data))
        + chunk_type
        + data
        + struct.pack(">I", zlib.crc32(chunk_type + data) & 0xFFFFFFFF)
    )


def _dist_point_to_segment(px: float, py: float, x1: float, y1: float, x2: float, y2: float) -> float:
    dx, dy = x2 - x1, y2 - y1
    seg_len_sq = dx * dx + dy * dy
    if seg_len_sq <= 1e-9:
        return math.hypot(px - x1, py - y1)
    t = max(0.0, min(1.0, ((px - x1) * dx + (py - y1) * dy) / seg_len_sq))
    return math.hypot(px - (x1 + t * dx), py - (y1 + t * dy))


def _is_in_vo_glyph(nx: float, ny: float) -> bool:
    """
    Evaluate bold geometric 'VO' monogram in normalized [0..1] icon coordinates.
    """
    stroke = 0.056

    # Left letter: 'V'
    d_v1 = _dist_point_to_segment(nx, ny, 0.21, 0.32, 0.34, 0.69)
    d_v2 = _dist_point_to_segment(nx, ny, 0.47, 0.32, 0.34, 0.69)
    if min(d_v1, d_v2) <= stroke:
        return True

    # Right letter: 'O' (clean geometric oval ring)
    cx, cy = 0.68, 0.505
    rx, ry = 0.145, 0.185
    norm_r = math.hypot((nx - cx) / rx, (ny - cy) / ry)
    if 0.60 <= norm_r <= 1.24:
        return True

    return False


def render_vo_png(size: int) -> bytes:
    """Render a crisp anti-aliased RGBA PNG of the blue-indigo 'VO' desktop icon."""
    scale = size / 256.0
    half = (size - 1) / 2.0
    box = 116.0 * scale
    r_corner = 52.0 * scale

    rows = []
    for y in range(size):
        row = bytearray([0])  # PNG filter type 0
        ny = (y + 0.5) / size
        for x in range(size):
            nx = (x + 0.5) / size
            dx = max(0.0, abs(x - half) - (box - r_corner))
            dy = max(0.0, abs(y - half) - (box - r_corner))
            dist = math.hypot(dx, dy) - r_corner
            if dist > 1.0:
                row.extend((0, 0, 0, 0))
                continue

            alpha = 255 if dist <= 0.0 else int(max(0.0, 1.0 - dist) * 255)

            # Blue (#2563eb) to Indigo (#4f46e5) diagonal gradient
            grad = 0.5 * nx + 0.5 * ny
            bg_r = int(37 + (79 - 37) * grad)
            bg_g = int(99 + (70 - 99) * grad)
            bg_b = int(235 + (229 - 235) * grad)

            # 2x2 supersampling for smooth crisp 'VO' letters even at 16x16 and 32x32
            hits = 0
            for sx in (-0.25, 0.25):
                for sy in (-0.25, 0.25):
                    if _is_in_vo_glyph((x + 0.5 + sx) / size, (y + 0.5 + sy) / size):
                        hits += 1

            if hits == 4:
                row.extend((255, 255, 255, alpha))
            elif hits == 0:
                row.extend((bg_r, bg_g, bg_b, alpha))
            else:
                blend = hits / 4.0
                r = int(bg_r * (1.0 - blend) + 255 * blend)
                g = int(bg_g * (1.0 - blend) + 255 * blend)
                b = int(bg_b * (1.0 - blend) + 255 * blend)
                row.extend((r, g, b, alpha))
        rows.append(bytes(row))

    ihdr = struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + _png_chunk(b"IHDR", ihdr)
        + _png_chunk(b"IDAT", zlib.compress(b"".join(rows), 9))
        + _png_chunk(b"IEND", b"")
    )


def build_ico(output_path: Path = OUT_ICO) -> Path:
    images = [(sz, render_vo_png(sz)) for sz in SIZES]
    count = len(images)

    # ICONDIR header: reserved=0, type=1 (ICO), count=N
    header = struct.pack("<HHH", 0, 1, count)
    entries = bytearray()
    payload = bytearray()
    offset = 6 + 16 * count

    for sz, png_bytes in images:
        dim = 0 if sz >= 256 else sz
        # ICONDIRENTRY: width, height, colorCount, reserved, planes, bitCount, bytesInRes, imageOffset
        entries.extend(struct.pack("<BBBBHHII", dim, dim, 0, 0, 1, 32, len(png_bytes), offset))
        payload.extend(png_bytes)
        offset += len(png_bytes)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_bytes(header + bytes(entries) + bytes(payload))
    return output_path


if __name__ == "__main__":
    path = build_ico()
    print(f"Generated Windows icon: {path} ({path.stat().st_size} bytes)")
