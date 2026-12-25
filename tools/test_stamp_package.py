"""Fixtures for stamp_package.py: the build identity in docProps/custom.xml (#16)."""
import io
import json
import shutil
import tempfile
import unittest
import zipfile
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

import build_ribbon_package
import sanitize_package
import stamp_package as stamper
from test_build_ribbon_package import ROOT_RELS, make_package

SHA = "0123456789abcdef0123456789abcdef01234567"
VALUES = {stamper.COMMIT: SHA, stamper.VERSION: "1.3.0", stamper.BUILD_TIME: "2026-12-17T20:00:00Z"}


class StampTests(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.folder)

    def test_stamp_reads_back_and_leaves_other_parts_unchanged(self) -> None:
        package = make_package(self.folder)
        with zipfile.ZipFile(package) as archive:
            before = {name: archive.read(name) for name in archive.namelist()}
        report = stamper.stamp(package, dict(VALUES))
        self.assertEqual(report["properties"], VALUES)
        self.assertEqual(stamper.read_stamp(package), VALUES)
        with zipfile.ZipFile(package) as archive:
            names = archive.namelist()
            self.assertEqual(names, [*before, stamper.CUSTOM_PART])
            for name in ("xl/workbook.xml", "xl/vbaProject.bin"):
                self.assertEqual(archive.read(name), before[name])
            self.assertIn(b'Id="rIdDateTimePickerBuild"', archive.read("_rels/.rels"))
            self.assertIn(b'PartName="/docProps/custom.xml"', archive.read("[Content_Types].xml"))
            custom = archive.read(stamper.CUSTOM_PART)
        self.assertIn(b'pid="2" name="DateTimePicker.SourceCommit"><vt:lpwstr>' + SHA.encode(), custom)
        self.assertEqual(sanitize_package.check_package(package), [])

    def test_stamp_after_the_ribbon_keeps_the_ribbon(self) -> None:
        package = make_package(self.folder)
        ribbon = Path(__file__).resolve().parent.parent / "src" / "ribbon"
        build_ribbon_package.inject(package, ribbon)
        stamper.stamp(package, dict(VALUES))
        self.assertEqual(build_ribbon_package.verify(package, ribbon), [])

    def test_a_package_with_custom_properties_is_refused(self) -> None:
        package = make_package(self.folder, {stamper.CUSTOM_PART: b"<Properties/>"})
        with self.assertRaisesRegex(build_ribbon_package.PackageError, "already has docProps/custom.xml"):
            stamper.stamp(package, dict(VALUES))
        relationship = (f'<Relationship Id="rId9" Type="{stamper.CUSTOM_REL_TYPE}" '
                        'Target="docProps/other.xml"/></Relationships>')
        package = make_package(self.folder, root_rels=ROOT_RELS.replace("</Relationships>", relationship))
        with self.assertRaisesRegex(build_ribbon_package.PackageError, "already has custom document properties"):
            stamper.stamp(package, dict(VALUES))

    def test_invalid_values_are_refused_before_anything_changes(self) -> None:
        package = make_package(self.folder)
        original = package.read_bytes()
        for name, value in ((stamper.COMMIT, SHA[:12]), (stamper.VERSION, "v1.3"),
                            (stamper.BUILD_TIME, "2026-12-17 20:00")):
            with self.subTest(name=name):
                with self.assertRaisesRegex(build_ribbon_package.PackageError, name):
                    stamper.stamp(package, VALUES | {name: value})
                self.assertEqual(package.read_bytes(), original)

    def test_read_stamp_refuses_a_missing_or_partial_stamp(self) -> None:
        with self.assertRaisesRegex(build_ribbon_package.PackageError, "has no docProps/custom.xml"):
            stamper.read_stamp(make_package(self.folder))
        package = make_package(self.folder)
        stamper.stamp(package, dict(VALUES))
        rewritten = self.folder / "partial.xlam"
        with zipfile.ZipFile(package) as source, zipfile.ZipFile(rewritten, "w") as target:
            for entry in source.infolist():
                payload = source.read(entry)
                if entry.filename == stamper.CUSTOM_PART:
                    payload = payload.replace(b"DateTimePicker.BuildTime", b"Other")
                target.writestr(entry, payload)
        with self.assertRaisesRegex(build_ribbon_package.PackageError, "custom properties"):
            stamper.read_stamp(rewritten)

    def test_command_line(self) -> None:
        package = make_package(self.folder)
        report = self.folder / "stamp.json"
        out, err = io.StringIO(), io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            code = stamper.main(["--package", str(package), "--commit", SHA, "--version", "1.3.0",
                                 "--report", str(report)])
        self.assertEqual(code, 0, err.getvalue())
        self.assertIn("PASS", out.getvalue())
        properties = json.loads(report.read_text(encoding="utf-8"))["properties"]
        self.assertRegex(properties[stamper.BUILD_TIME], stamper.FORMATS[stamper.BUILD_TIME])
        with redirect_stdout(out), redirect_stderr(err):
            code = stamper.main(["--package", str(package), "--commit", SHA, "--version", "1.3.0"])
        self.assertEqual(code, 1)
        self.assertIn("already has docProps/custom.xml", err.getvalue())


if __name__ == "__main__":
    unittest.main()
