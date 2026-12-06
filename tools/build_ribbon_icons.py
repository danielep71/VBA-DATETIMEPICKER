#!/usr/bin/env python3
"""Draw the custom Ribbon icons from their source in this file (#238, #247).

The five icons are one set in the style of the in-grid calendar icon
(assets/DP_GridIcon_64.png): white card, light grey rounded border, blue 326EBA
header band and blue glyphs, 64 x 64 RGBA:

    dp_show_picker   Show Picker   the in-grid calendar, pixel for pixel
    dp_reset         Reset         the calendar with a circular-arrows badge
    dp_demo          Demo          a presentation board with three people
    dp_today         Insert Today  a tear-off calendar page with a large day number (#256)
    dp_now           Insert Now    a stopwatch above a label that reads NOW (#256)

Shapes are defined in a 32-unit square and rendered at 64 pixels. Every pixel
is sampled on an 8 x 8 grid and the samples are averaged, which anti-aliases
the edges. Show Picker and the Reset base are the decoded in-grid icon. Only the
Python standard library is used, so the output does not depend on an imaging
library.

Usage:
    python tools/build_ribbon_icons.py            write src/ribbon/images/<name>.png
    python tools/build_ribbon_icons.py --check    compare the tracked files, pixel by pixel

--check exits with 1 when a tracked icon is missing or differs from its drawing
in any pixel. It compares decoded pixels, not file bytes, because zlib builds
may compress the same pixels differently.
"""

from __future__ import annotations

import argparse
import math
import struct
import sys
import zlib
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
IMAGES = ROOT / "src" / "ribbon" / "images"
GRID_ICON = ROOT / "assets" / "DP_GridIcon_64.png"
SIZE = 32
PIXELS = 64
SAMPLES = 8
PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"

Color = tuple[int, int, int, int]
Inside = Callable[[float, float], bool]
Pixels = list[list[Color]]

BLUE: Color = (0x32, 0x6E, 0xBA, 255)
LIGHT_BLUE: Color = (0x7E, 0xA7, 0xDC, 255)
DARK_BLUE: Color = (0x24, 0x52, 0x8E, 255)
EDGE: Color = (0xAF, 0xBB, 0xC5, 255)
GREY: Color = (0xE6, 0xE8, 0xEC, 255)
HEAD: Color = (0xD6, 0xDE, 0xE9, 255)
WHITE: Color = (255, 255, 255, 255)

@dataclass(frozen=True)
class Shape:
    """A filled region and the box outside which it is never inside."""

    inside: Inside
    box: tuple[float, float, float, float]
    color: Color


def rounded_rect(x0: float, y0: float, x1: float, y1: float, radius: float, color: Color) -> Shape:
    def inside(x: float, y: float) -> bool:
        cx = min(max(x, x0 + radius), x1 - radius)
        cy = min(max(y, y0 + radius), y1 - radius)
        return (x - cx) ** 2 + (y - cy) ** 2 <= radius * radius

    return Shape(inside, (x0, y0, x1, y1), color)


def polygon(points: list[tuple[float, float]], color: Color) -> Shape:
    """A convex polygon, in either winding order."""

    def inside(x: float, y: float) -> bool:
        signs = set()
        for (ax, ay), (bx, by) in zip(points, points[1:] + points[:1], strict=True):
            cross = (bx - ax) * (y - ay) - (by - ay) * (x - ax)
            if cross:
                signs.add(cross > 0)
        return len(signs) < 2

    xs = [p[0] for p in points]
    ys = [p[1] for p in points]
    return Shape(inside, (min(xs), min(ys), max(xs), max(ys)), color)


def ring_arc(cx: float, cy: float, radius: float, width: float, start: float, end: float, color: Color) -> Shape:
    """A band from radius - width to radius, from start to end degrees clockwise from 3 o'clock."""
    span = (end - start) % 360

    def inside(x: float, y: float) -> bool:
        distance = math.hypot(x - cx, y - cy)
        if distance < radius - width or distance > radius:
            return False
        angle = math.degrees(math.atan2(y - cy, x - cx))
        return (angle - start) % 360 <= span

    return Shape(inside, (cx - radius, cy - radius, cx + radius, cy + radius), color)


def ring(cx: float, cy: float, radius: float, width: float, color: Color) -> Shape:
    """A closed band from radius - width to radius."""

    def inside(x: float, y: float) -> bool:
        return radius - width <= math.hypot(x - cx, y - cy) <= radius

    return Shape(inside, (cx - radius, cy - radius, cx + radius, cy + radius), color)


def stroke(x0: float, y0: float, x1: float, y1: float, width: float, color: Color) -> Shape:
    """A line from (x0, y0) to (x1, y1), width units wide, with round ends."""
    dx, dy = x1 - x0, y1 - y0
    length = dx * dx + dy * dy
    half = width / 2

    def inside(x: float, y: float) -> bool:
        share = max(0.0, min(1.0, ((x - x0) * dx + (y - y0) * dy) / length)) if length else 0.0
        return math.hypot(x - (x0 + share * dx), y - (y0 + share * dy)) <= half

    return Shape(inside, (min(x0, x1) - half, min(y0, y1) - half, max(x0, x1) + half, max(y0, y1) + half), color)


def circle(cx: float, cy: float, radius: float, color: Color) -> Shape:
    return rounded_rect(cx - radius, cy - radius, cx + radius, cy + radius, radius, color)


def arrow_head(cx: float, cy: float, radius: float, width: float, angle: float, size: float,
               color: Color) -> Shape:
    """A triangle at angle degrees on the middle of a ring, pointing clockwise."""
    a = math.radians(angle)
    middle = radius - width / 2
    px, py = cx + middle * math.cos(a), cy + middle * math.sin(a)
    nx, ny = math.cos(a), math.sin(a)
    tx, ty = -math.sin(a), math.cos(a)
    half = size * 0.62
    return polygon([(px + nx * half, py + ny * half), (px - nx * half, py - ny * half),
                    (px + tx * size, py + ty * size)], color)


def grid_icon() -> Pixels:
    """The in-grid calendar icon the VBA embeds, decoded from its reference PNG."""
    return decode_png(GRID_ICON.read_bytes())


def over(base: Pixels, top: Pixels) -> Pixels:
    """Paint top over base with straight-alpha compositing."""
    result: Pixels = []
    for base_row, top_row in zip(base, top, strict=True):
        line: list[Color] = []
        for base_pixel, top_pixel in zip(base_row, top_row, strict=True):
            (br, bg, bb, ba), (tr, tg, tb, ta) = base_pixel, top_pixel
            if ta == 0 or ba == 0:
                line.append(base_pixel if ta == 0 else top_pixel)
                continue
            alpha = ta + ba * (255 - ta) / 255
            red, green, blue = (round((t * ta + b * ba * (255 - ta) / 255) / alpha)
                                for t, b in ((tr, br), (tg, bg), (tb, bb)))
            line.append((red, green, blue, round(alpha)))
        result.append(line)
    return result


BADGE_X, BADGE_Y = 23.5, 24.0


def badge_disc() -> list[Shape]:
    """The white-edged blue disc in the lower right corner that every badge sits on."""
    return [circle(BADGE_X, BADGE_Y, 8.7, WHITE), circle(BADGE_X, BADGE_Y, 7.3, BLUE)]


def reset_badge() -> list[Shape]:
    cx, cy, radius, width, head = BADGE_X, BADGE_Y, 4.9, 1.6, 2.6
    return badge_disc() + [
        ring_arc(cx, cy, radius, width, 200, 330, WHITE), arrow_head(cx, cy, radius, width, 330, head, WHITE),
        ring_arc(cx, cy, radius, width, 20, 150, WHITE), arrow_head(cx, cy, radius, width, 150, head, WHITE)]


def today_page() -> list[Shape]:
    """A tear-off calendar page: binder rings, a blue header band and a large day number."""
    shapes = [rounded_rect(3.0, 4.0, 29.0, 30.5, 3.0, EDGE), rounded_rect(3.6, 4.6, 28.4, 29.9, 2.5, WHITE),
              rounded_rect(3.0, 4.0, 29.0, 11.5, 3.0, BLUE), rounded_rect(3.0, 8.0, 29.0, 11.5, 0, BLUE)]
    for x in (10.2, 21.8):
        shapes += [rounded_rect(x - 1.5, 1.5, x + 1.5, 7.5, 1.5, WHITE),
                   rounded_rect(x - 0.9, 2.1, x + 0.9, 6.9, 0.9, EDGE)]
    # The number 9: a round head, a stem on its right and a hook to the lower left
    return shapes + [ring(15.6, 17.9, 4.6, 2.5, BLUE), stroke(18.95, 18.0, 18.95, 23.0, 2.5, BLUE),
                     ring_arc(14.6, 22.6, 5.6, 2.5, 0, 125, BLUE)]


def now_watch() -> list[Shape]:
    """A stopwatch above a blue label that reads NOW."""
    cx, cy = 16.0, 12.6
    shapes = [rounded_rect(14.0, 1.0, 18.0, 3.4, 0.9, BLUE), rounded_rect(15.1, 2.8, 16.9, 4.4, 0, BLUE),
              stroke(23.2, 5.0, 24.6, 3.6, 1.8, BLUE), circle(cx, cy, 9.4, BLUE), circle(cx, cy, 7.2, WHITE)]
    for x0, y0, x1, y1 in ((cx, cy - 6.3, cx, cy - 5.0), (cx + 6.3, cy, cx + 5.0, cy),
                           (cx, cy + 6.3, cx, cy + 5.0), (cx - 6.3, cy, cx - 5.0, cy)):
        shapes.append(stroke(x0, y0, x1, y1, 1.0, LIGHT_BLUE))
    shapes += [stroke(cx, cy, cx + 2.6, cy - 4.4, 1.5, DARK_BLUE), circle(cx, cy, 1.3, DARK_BLUE)]
    top, bottom, width = 25.2, 28.4, 1.5
    letters = [stroke(7.85, top, 7.85, bottom, width, WHITE), stroke(10.35, top, 10.35, bottom, width, WHITE),
               stroke(7.85, top, 10.35, bottom, width, WHITE),
               rounded_rect(12.7, top - 0.75, 17.3, bottom + 0.75, 2.3, WHITE),
               rounded_rect(14.2, top + 0.75, 15.8, bottom - 0.75, 0.8, BLUE)]
    points = [(19.65, top), (20.9, bottom), (21.9, 26.0), (22.9, bottom), (24.15, top)]
    letters += [stroke(ax, ay, bx, by, width, WHITE) for (ax, ay), (bx, by) in zip(points, points[1:], strict=False)]
    return shapes + [rounded_rect(2.0, 23.0, 30.0, 30.6, 2.6, BLUE)] + letters


def person(x: float, color: Color) -> list[Shape]:
    return [rounded_rect(x - 5.4, 23.9, x + 5.4, 34, 5.0, WHITE), rounded_rect(x - 4.8, 24.5, x + 4.8, 34, 4.4, color),
            circle(x, 20.0, 3.9, WHITE), circle(x, 20.0, 3.3, EDGE), circle(x, 20.0, 2.7, HEAD)]


def demo() -> list[Shape]:
    shapes = [rounded_rect(1.5, 1.8, 30.5, 21.0, 2.2, EDGE), rounded_rect(2.0, 2.3, 30.0, 20.5, 1.7, WHITE),
              rounded_rect(1.5, 1.8, 30.5, 5.8, 2.2, BLUE), rounded_rect(2.0, 4.6, 30.0, 5.8, 0, WHITE)]
    for y in (7.0, 9.4, 11.8):
        shapes += [rounded_rect(4.3, y, 5.9, y + 1.4, 0.3, BLUE), rounded_rect(7.0, y, 14.2, y + 1.4, 0.3, GREY)]
    cx, cy, radius, width = 22.4, 10.2, 4.3, 2.2
    shapes += [ring_arc(cx, cy, radius, width, 270, 30, BLUE), ring_arc(cx, cy, radius, width, 30, 150, LIGHT_BLUE),
               ring_arc(cx, cy, radius, width, 150, 270, EDGE)]
    return shapes + person(8.0, BLUE) + person(24.0, DARK_BLUE) + person(16.0, LIGHT_BLUE)


ICONS: dict[str, Callable[[], Pixels]] = {
    "dp_show_picker": grid_icon,
    "dp_reset": lambda: over(grid_icon(), render(reset_badge())),
    "dp_demo": lambda: render(demo()),
    "dp_today": lambda: render(today_page()),
    "dp_now": lambda: render(now_watch()),
}


def render(shapes: list[Shape], size: int = PIXELS) -> Pixels:
    """Average SAMPLES x SAMPLES samples per pixel; later shapes paint over earlier ones."""
    scale = SIZE / size
    count = SAMPLES * SAMPLES
    pixels: Pixels = []
    for row in range(size):
        line: list[Color] = []
        for col in range(size):
            red = green = blue = alpha = 0
            for sy in range(SAMPLES):
                y = (row + (sy + 0.5) / SAMPLES) * scale
                for sx in range(SAMPLES):
                    x = (col + (sx + 0.5) / SAMPLES) * scale
                    for shape in reversed(shapes):
                        x0, y0, x1, y1 = shape.box
                        if x0 <= x <= x1 and y0 <= y <= y1 and shape.inside(x, y):
                            r, g, b, a = shape.color
                            red += r * a
                            green += g * a
                            blue += b * a
                            alpha += a
                            break
            if alpha:
                line.append((round(red / alpha), round(green / alpha), round(blue / alpha), round(alpha / count)))
            else:
                line.append((0, 0, 0, 0))
        pixels.append(line)
    return pixels


def encode_png(pixels: Pixels) -> bytes:
    """8-bit RGBA PNG, filter type 0 on every row."""
    height, width = len(pixels), len(pixels[0])
    raw = b"".join(b"\x00" + bytes(channel for pixel in row for channel in pixel) for row in pixels)

    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    header = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    return PNG_SIGNATURE + chunk(b"IHDR", header) + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b"")


def decode_png(data: bytes) -> Pixels:
    """Decode a non-interlaced 8-bit RGBA PNG with any of the five row filters."""
    if not data.startswith(PNG_SIGNATURE):
        raise ValueError("not a PNG file")
    position, idat, header = len(PNG_SIGNATURE), b"", b""
    while position < len(data):
        (length,) = struct.unpack(">I", data[position:position + 4])
        kind = data[position + 4:position + 8]
        body = data[position + 8:position + 8 + length]
        position += 12 + length
        if kind == b"IHDR":
            header = body
        elif kind == b"IDAT":
            idat += body
        elif kind == b"IEND":
            break
    width, height, depth, color_type, _compression, _filter, interlace = struct.unpack(">IIBBBBB", header)
    if (depth, color_type, interlace) != (8, 6, 0):
        raise ValueError("only non-interlaced 8-bit RGBA PNG files are supported")
    raw = zlib.decompress(idat)
    stride = width * 4
    previous = bytearray(stride)
    pixels: Pixels = []
    for row in range(height):
        start = row * (stride + 1)
        kind, line = raw[start], bytearray(raw[start + 1:start + 1 + stride])
        for i in range(stride):
            left = line[i - 4] if i >= 4 else 0
            up = previous[i]
            upper_left = previous[i - 4] if i >= 4 else 0
            if kind == 1:
                line[i] = (line[i] + left) & 0xFF
            elif kind == 2:
                line[i] = (line[i] + up) & 0xFF
            elif kind == 3:
                line[i] = (line[i] + (left + up) // 2) & 0xFF
            elif kind == 4:
                guess = left + up - upper_left
                pa, pb, pc = abs(guess - left), abs(guess - up), abs(guess - upper_left)
                predictor = left if pa <= pb and pa <= pc else up if pb <= pc else upper_left
                line[i] = (line[i] + predictor) & 0xFF
            elif kind != 0:
                raise ValueError(f"unknown PNG filter type {kind}")
        pixels.append([(line[i], line[i + 1], line[i + 2], line[i + 3]) for i in range(0, stride, 4)])
        previous = line
    return pixels


def check(images: Path = IMAGES) -> list[str]:
    """Findings for tracked icons that are missing or differ from their drawing."""
    findings = []
    for name, draw in ICONS.items():
        path = images / f"{name}.png"
        if not path.is_file():
            findings.append(f"{path.name}: missing")
            continue
        try:
            tracked = decode_png(path.read_bytes())
        except (ValueError, zlib.error, struct.error) as error:
            findings.append(f"{path.name}: cannot be decoded ({error})")
            continue
        expected = draw()
        if tracked != expected:
            changed = sum(a != b for row_a, row_b in zip(tracked, expected, strict=False)
                          for a, b in zip(row_a, row_b, strict=False))
            findings.append(f"{path.name}: differs from its drawing in tools/build_ribbon_icons.py "
                            f"({changed} pixels, or a different size)")
    return findings


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--check", action="store_true", help="compare the tracked icons instead of writing them")
    parser.add_argument("--images", type=Path, default=IMAGES, help="folder of the icons (default: src/ribbon/images)")
    args = parser.parse_args()
    if args.check:
        findings = check(args.images)
        for finding in findings:
            print(finding)
        print("Ribbon icons: " + ("FAIL" if findings else "PASS"))
        return 1 if findings else 0
    args.images.mkdir(parents=True, exist_ok=True)
    for name, draw in ICONS.items():
        (args.images / f"{name}.png").write_bytes(encode_png(draw()))
        print(f"wrote {name}.png")
    return 0


if __name__ == "__main__":
    sys.exit(main())
