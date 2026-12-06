"""Fixtures for build_ribbon_icons.py: the tracked Ribbon icons match their drawing (#238, #247)."""
import io
import shutil
import struct
import tempfile
import unittest
import zlib
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

import build_ribbon_icons as icons

BLUE = (0x32, 0x6E, 0xBA, 255)
WHITE = (255, 255, 255, 255)
CLEAR = (0, 0, 0, 0)


class RibbonIconTests(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = Path(tempfile.mkdtemp())

    def tearDown(self) -> None:
        shutil.rmtree(self.folder)

    def copy_icons(self) -> Path:
        target = self.folder / "images"
        shutil.copytree(icons.IMAGES, target)
        return target

    def test_tracked_icons_match_their_drawing(self) -> None:
        self.assertEqual(icons.check(), [])

    def test_every_icon_is_64_pixels_in_the_calendar_palette(self) -> None:
        for name, draw in icons.ICONS.items():
            pixels = draw()
            with self.subTest(icon=name):
                self.assertEqual((len(pixels), len(pixels[0])), (64, 64))
                self.assertEqual(pixels[0][0], CLEAR)
                self.assertTrue(all(abs(a - b) <= 2 for a, b in zip(pixels[8][32][:3], BLUE[:3], strict=True)))
                self.assertIn(WHITE, {pixel for row in pixels for pixel in row})

    def test_show_picker_is_the_in_grid_icon(self) -> None:
        self.assertEqual(icons.ICONS["dp_show_picker"](), icons.grid_icon())

    def test_reset_is_the_in_grid_icon_with_a_badge(self) -> None:
        grid, reset = icons.grid_icon(), icons.ICONS["dp_reset"]()
        changed = {(row, col) for row in range(64) for col in range(64) if grid[row][col] != reset[row][col]}
        self.assertTrue(changed)
        self.assertGreaterEqual(min(row for row, _ in changed), 28)
        self.assertGreaterEqual(min(col for _, col in changed), 28)
        self.assertEqual(reset[48][47], BLUE)
        self.assertEqual(reset[40][47], WHITE)

    def test_today_and_now_are_the_in_grid_icon_with_their_own_badge(self) -> None:
        grid = icons.grid_icon()
        reset, today, now = (icons.ICONS[name]() for name in ("dp_reset", "dp_today", "dp_now"))
        for name, pixels in (("dp_today", today), ("dp_now", now)):
            with self.subTest(icon=name):
                changed = {(row, col) for row in range(64) for col in range(64) if grid[row][col] != pixels[row][col]}
                self.assertGreaterEqual(min(row for row, _ in changed), 28)
                self.assertGreaterEqual(min(col for _, col in changed), 28)
                self.assertNotEqual(pixels, reset)
        self.assertNotEqual(today, now)
        self.assertEqual(today[48][47], WHITE)
        self.assertEqual(today[48][41], BLUE)
        self.assertEqual(now[44][47], WHITE)
        self.assertEqual(now[52][43], BLUE)

    def test_over_keeps_the_base_under_a_clear_top(self) -> None:
        grid = icons.grid_icon()
        clear = [[CLEAR] * 64 for _ in range(64)]
        self.assertEqual(icons.over(grid, clear), grid)

    def test_png_round_trip_keeps_every_pixel(self) -> None:
        pixels = icons.ICONS["dp_reset"]()
        self.assertEqual(icons.decode_png(icons.encode_png(pixels)), pixels)

    def test_decoder_reverses_every_row_filter(self) -> None:
        pixels = icons.render(icons.demo())
        stride = 64 * 4
        rows = [bytes(channel for pixel in row for channel in pixel) for row in pixels]
        raw = bytearray()
        previous = bytes(stride)
        for index, row in enumerate(rows):
            kind = index % 5
            out = bytearray()
            for i in range(stride):
                left = row[i - 4] if i >= 4 else 0
                up = previous[i]
                upper_left = previous[i - 4] if i >= 4 else 0
                if kind == 1:
                    out.append((row[i] - left) & 0xFF)
                elif kind == 2:
                    out.append((row[i] - up) & 0xFF)
                elif kind == 3:
                    out.append((row[i] - (left + up) // 2) & 0xFF)
                elif kind == 4:
                    guess = left + up - upper_left
                    pa, pb, pc = abs(guess - left), abs(guess - up), abs(guess - upper_left)
                    predictor = left if pa <= pb and pa <= pc else up if pb <= pc else upper_left
                    out.append((row[i] - predictor) & 0xFF)
                else:
                    out.append(row[i])
            raw += bytes([kind]) + out
            previous = row
        encoded = icons.encode_png(pixels)
        idat_start = encoded.index(b"IDAT") - 4
        (length,) = struct.unpack(">I", encoded[idat_start:idat_start + 4])
        data = zlib.compress(bytes(raw))
        chunk = struct.pack(">I", len(data)) + b"IDAT" + data + struct.pack(">I", zlib.crc32(b"IDAT" + data))
        refiltered = encoded[:idat_start] + chunk + encoded[idat_start + 12 + length:]
        self.assertEqual(icons.decode_png(refiltered), pixels)

    def test_check_reports_a_changed_pixel(self) -> None:
        images = self.copy_icons()
        pixels = icons.decode_png((images / "dp_demo.png").read_bytes())
        pixels[10][10] = (255, 0, 0, 255)
        (images / "dp_demo.png").write_bytes(icons.encode_png(pixels))
        findings = icons.check(images)
        self.assertEqual(len(findings), 1)
        self.assertIn("dp_demo.png: differs from its drawing", findings[0])
        self.assertIn("1 pixels", findings[0])

    def test_check_reports_a_missing_or_unreadable_icon(self) -> None:
        images = self.copy_icons()
        (images / "dp_reset.png").unlink()
        (images / "dp_show_picker.png").write_bytes(b"not a png")
        self.assertEqual(icons.check(images), ["dp_show_picker.png: cannot be decoded (not a PNG file)",
                                               "dp_reset.png: missing"])

    def test_cli_writes_then_checks(self) -> None:
        images = self.folder / "built"
        with redirect_stdout(io.StringIO()):
            with mock.patch("sys.argv", ["build_ribbon_icons.py", "--images", str(images)]):
                self.assertEqual(icons.main(), 0)
            with mock.patch("sys.argv", ["build_ribbon_icons.py", "--check", "--images", str(images)]):
                self.assertEqual(icons.main(), 0)
            (images / "dp_demo.png").unlink()
            with mock.patch("sys.argv", ["build_ribbon_icons.py", "--check", "--images", str(images)]):
                self.assertEqual(icons.main(), 1)


if __name__ == "__main__":
    unittest.main()
