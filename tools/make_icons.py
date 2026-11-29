#!/usr/bin/env python3
"""Генерирует иконки сайта: 192, 512 и apple-touch-icon 180.

Рисунок простой: таёжно-зелёный квадрат со скруглёнными углами и белая галочка.
Используется Pillow, если он установлен; иначе PNG собирается вручную
(zlib + struct), чтобы скрипт работал без зависимостей.

Запуск:
    python tools/make_icons.py
"""

from __future__ import annotations

import struct
import sys
import zlib
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIR = PROJECT_ROOT / "docs" / "icons"

GREEN = (43, 94, 74)
WHITE = (255, 255, 255)
# Галочка в долях размера: две точки и вершина.
CHECK_POINTS = [(0.24, 0.53), (0.42, 0.71), (0.76, 0.33)]
CORNER_RADIUS = 0.20
STROKE = 0.09


def scaled_points(size: int) -> list[tuple[float, float]]:
    return [(x * size, y * size) for x, y in CHECK_POINTS]


def distance_to_segment(px: float, py: float, ax: float, ay: float, bx: float, by: float) -> float:
    dx = bx - ax
    dy = by - ay
    if dx == 0 and dy == 0:
        return ((px - ax) ** 2 + (py - ay) ** 2) ** 0.5
    t = ((px - ax) * dx + (py - ay) * dy) / (dx * dx + dy * dy)
    t = max(0.0, min(1.0, t))
    return ((px - (ax + t * dx)) ** 2 + (py - (ay + t * dy)) ** 2) ** 0.5


def inside_rounded(x: float, y: float, size: float, radius: float) -> bool:
    if x < 0 or y < 0 or x >= size or y >= size:
        return False
    dx = max(radius - x, 0.0, x - (size - radius))
    dy = max(radius - y, 0.0, y - (size - radius))
    return dx * dx + dy * dy <= radius * radius


def check_near(x: float, y: float, points: list[tuple[float, float]], half_width: float) -> bool:
    for index in range(len(points) - 1):
        ax, ay = points[index]
        bx, by = points[index + 1]
        if distance_to_segment(x, y, ax, ay, bx, by) <= half_width:
            return True
    return False


def render_pixels(size: int) -> list[bytearray]:
    """Возвращает строки RGBA-пикселей: непрозрачный квадрат с галочкой."""
    radius = size * CORNER_RADIUS
    points = scaled_points(size)
    half_width = size * STROKE / 2

    rows: list[bytearray] = []
    for y in range(size):
        row = bytearray()
        for x in range(size):
            cx = x + 0.5
            cy = y + 0.5
            if not inside_rounded(cx, cy, size, radius):
                row += bytes((0, 0, 0, 0))
                continue
            if check_near(cx, cy, points, half_width):
                row += bytes(WHITE + (255,))
            else:
                row += bytes(GREEN + (255,))
        rows.append(row)
    return rows


def write_png(path: Path, size: int, rows: list[bytearray]) -> None:
    raw = b"".join(b"\x00" + bytes(row) for row in rows)
    compressed = zlib.compress(raw, 9)

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    header = struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0)
    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) + chunk(b"IDAT", compressed) + chunk(b"IEND", b"")
    path.write_bytes(png)


def make_with_pillow(size: int, path: Path) -> None:
    from PIL import Image, ImageDraw

    image = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    radius = int(round(size * CORNER_RADIUS))
    draw.rounded_rectangle([0, 0, size - 1, size - 1], radius=radius, fill=GREEN + (255,))
    draw.line(
        [(int(round(x)), int(round(y))) for x, y in scaled_points(size)],
        fill=WHITE + (255,),
        width=max(3, int(round(size * STROKE))),
        joint="curve",
    )
    image.save(path)


def make_without_pillow(size: int, path: Path) -> None:
    write_png(path, size, render_pixels(size))


def main() -> int:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    try:
        import PIL  # noqa: F401
        backend = "Pillow"
        maker = make_with_pillow
    except ImportError:
        backend = "чистый Python (без Pillow)"
        maker = make_without_pillow

    targets = [
        (192, "icon-192.png"),
        (512, "icon-512.png"),
        (180, "apple-touch-icon.png"),
    ]

    for size, name in targets:
        path = OUTPUT_DIR / name
        maker(size, path)
        print(f"{path.relative_to(PROJECT_ROOT)} — {size}x{size}, {path.stat().st_size} байт")

    print(f"Способ: {backend}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
