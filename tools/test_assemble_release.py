"""Fixtures for tools/assemble_release.py: complete, incomplete and inconsistent input (#222).

The evidence folders are synthetic copies of what tools/Certify-Excel.ps1 and
the build scripts write; the packages are minimal Office-shaped archives.
"""
import argparse
import copy
import hashlib
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from typing import Any
from unittest import mock

import assemble_release
import check_release
import stamp_package
from test_tooling import write_clean_package

REGISTRY = (
    "Private Function TST_DP_SuiteRegistry() As Collection\r\n"
    '        TST_DP_RegisterSuite Registry, "Environment", TST_DP_SUITE_CORE\r\n'
    '        TST_DP_RegisterSuite Registry, "DemoBuilder", TST_DP_SUITE_DEMO\r\n'
    '        TST_DP_RegisterSuite Registry, "UISmoke", TST_DP_SUITE_UISMOKE\r\n'
    "End Function\r\n"
)
CHANGELOG = (
    "# Changelog\n\n"
    "## [Unreleased]\n\n"
    "## [1.4.0] - 2027-03-20\n\n"
    "- A starter workbook.\n\n"
    '<a id="v123"></a>\n\n'
    "## [1.2.3] - 2026-11-24\n\n"
    "### Fixed\n\n"
    "- A fix described in [the manual](docs/USER_MANUAL.md) and [#5](https://example.invalid/5).\n\n"
    "---\n\n"
    "## [1.2.2] - 2026-10-01\n\n"
    "- Older.\n"
)
ATTRIBUTES = ("* text=auto eol=lf\n*.bas text eol=crlf\n*.cls text eol=crlf\n*.frm text eol=crlf\n"
              "*.frx binary\n*.png binary\nsrc/ribbon/*.xml text eol=crlf\n")
PROJECTS: dict[str, Any] = {"configurations": {
    "packaged-hosts": {
        "modules": ["src/modules/M_DatePicker.bas", "src/forms/UF_DatePicker.frm", "test/M_cDP_TestSupport.bas"],
        "document_modules": ["src/addin/ThisWorkbook.cls"], "ribbon": "src/ribbon/customUI.xml"},
    "starter": {
        "modules": ["src/modules/M_DatePicker.bas", "src/forms/UF_DatePicker.frm"],
        "document_modules": ["src/starter/ThisWorkbook.cls"]}}}
# Checkout bytes: CRLF where .gitattributes asks for it, so the working tree is what a checkout writes.
SOURCES = {
    "src/modules/M_DatePicker.bas": b'Attribute VB_Name = "M_DatePicker"\r\nOption Explicit\r\n',
    "src/forms/UF_DatePicker.frm": b"VERSION 5.00\r\n",
    "src/forms/UF_DatePicker.frx": b"\x00\x01\r\n\x02",
    "src/addin/ThisWorkbook.cls": b"VERSION 1.0 CLASS\r\n",
    "src/starter/ThisWorkbook.cls": b"VERSION 1.0 CLASS\r\n' starter\r\n",
    "src/public-surface.json": b"{}\n",
    "src/ribbon/customUI.xml": b"<customUI/>\r\n",
    "src/ribbon/_rels/customUI.xml.rels": b"<Relationships/>\n",
    "src/ribbon/images/dp_today.png": b"\x89PNG\r\n\x1a\n",
    "demo/M_DP_DEMO.bas": b'Attribute VB_Name = "M_DP_DEMO"\r\n',
    "tools/Build-Addin.ps1": b"# build\n",
    "tools/vba-projects.json": json.dumps(PROJECTS).encode("ascii") + b"\n",
    ".github/scripts/check-ribbon-resources.py": b"# check\n",
    ".github/workflows/other.yml": b"name: not an input\n",
}
BANNER = "'" + "-" * 79 + "\r\n"
INTEGRATIONS = (
    "Public Sub TST_DP_RunSuite_CallbackResolution()\r\n"
    + BANNER + "' RESOLVE THE WORKBOOK RIBBON_DEMO WOULD USE\r\n" + BANNER
    + "        TST_DP_AssertTrue \"Not demo-only\", True\r\n"
    + BANNER + "' RIBBON DEMO TOGGLES AND RESTORES AN EXISTING SHEET\r\n" + BANNER
    + "    'Toggle once and back\r\n"
    + "        TST_DP_AssertEqualsString \"Ribbon_Demo resolves\", vbNullString, RunError\r\n"
    + "    'TST_DP_AssertTrue in a comment is not counted\r\n"
    + "        TST_DP_AssertTrue \"Ribbon_Demo toggles the demo sheet\", Toggled\r\n"
    + BANNER + "' EXIT PROCEDURE\r\n" + BANNER
    + "        TST_DP_AssertTrue \"After the section\", True\r\n"
    + "End Sub\r\n"
)
DEMO_ONLY = 2
TOTALS = {"standard": 20, "ui_smoke": 23}
SUITES = {"standard": 2, "ui_smoke": 3}


def harness(pack: str, *, run: int | None = None, suites: int | None = None) -> dict[str, Any]:
    total = TOTALS[pack] if run is None else run
    dispatched = SUITES[pack] if suites is None else suites
    return {"status": "RAN", "error": None, "state": "PASS", "run": total, "passed": total, "failed": 0,
            "cleanup_failures": 0, "suites_dispatched": dispatched, "suites_completed": dispatched,
            "summary_line": f"State=PASS; Run={total}; Passed={total}; Failed=0; CleanupFailures=0"}


def host() -> dict[str, Any]:
    return {"os": "Windows 11 (fixture)", "excel_build": "Version 2611 (build 1)", "office_bitness": "64-bit",
            "scaling": "100%", "monitors": "1", "other_addins": "none",
            "load_mode": "xlam opened read-only by tools/Certify-Excel.ps1"}


class AssembleFixture(unittest.TestCase):
    """A candidate commit of one version with complete evidence for it."""

    version = "1.2.3"

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        base = Path(self.temp.name)
        self.root = base / "repo"
        self.root.mkdir()
        for args in (("init", "-q"), ("config", "user.name", "Fixture"),
                     ("config", "user.email", "fixture@example.invalid")):
            self.git(*args)
        (self.root / "VERSION").write_text("1.2.2\n")
        self.git("add", ".")
        self.git("commit", "-qm", "previous release")
        self.git("tag", "-a", "v1.2.2", "-m", "previous")
        (self.root / "VERSION").write_text(f"{self.version}\n")
        (self.root / "CHANGELOG.md").write_text(CHANGELOG)
        (self.root / "test").mkdir()
        (self.root / "test" / "M_cDP_TestSupport.bas").write_bytes(REGISTRY.encode("ascii"))
        (self.root / "test" / "M_cDP_TestIntegrations.bas").write_bytes(INTEGRATIONS.encode("ascii"))
        (self.root / ".gitattributes").write_text(ATTRIBUTES)
        for name, data in SOURCES.items():
            (self.root / name).parent.mkdir(parents=True, exist_ok=True)
            (self.root / name).write_bytes(data)
        self.git("add", ".")
        self.git("commit", "-qm", "candidate")
        self.sha = self.git("rev-parse", "HEAD").strip()
        self.git("update-ref", "refs/remotes/origin/main", self.sha)

        self.assets = base / "release-assets"
        self.assets.mkdir()
        self.hashes: dict[str, tuple[str, int]] = {}
        for host_name, name in check_release.package_names(self.version).items():
            self.write_package(self.assets / name, ribbon=host_name != check_release.STARTER)
            data = (self.assets / name).read_bytes()
            self.hashes[host_name] = (hashlib.sha256(data).hexdigest(), len(data))
        (self.assets / f"DATETIMEPICKER-user-manual-v{self.version}.pdf").write_bytes(b"%PDF-1.7 fixture")

        self.evidence = base / "evidence"
        self.summaries: dict[str, dict[str, Any]] = {}
        for pack, entry in assemble_release.PACKS.items():
            self.summaries[f"source-{pack}"] = self.common(assemble_release.CERTIFY) | {
                "mode": "source", "entry_point": entry, "harness": harness(pack), "host": host()}
        for host_name in ("xlam", "xlsm"):
            digest, size = self.hashes[host_name]
            self.summaries[f"{host_name}-build"] = self.common(assemble_release.BUILDER) | {
                "kind": assemble_release.KINDS[host_name], "configuration": "packaged-hosts",
                "package": {"file": "built", "bytes": size, "sha256": digest, "sha256_after_reopen": digest},
                "metadata": {"status": "PASS"}, "stamp": {"status": "PASS"}}
            self.summaries[f"{host_name}-run"] = self.common(assemble_release.CERTIFY) | {
                "mode": "package", "host": host(),
                "package": {"file": "built", "host": host_name, "bytes": size, "sha256": digest},
                "packs": {pack: {"entry_point": entry, "compile": {"status": "PASS"},
                                 "harness": harness(pack, run=TOTALS[pack] + (DEMO_ONLY if host_name == "xlsm" else 0)),
                                 "sha256_after": digest} for pack, entry in assemble_release.PACKS.items()}}
        if check_release.STARTER in self.hashes:
            digest, size = self.hashes[check_release.STARTER]
            self.summaries["starter-build"] = self.common(assemble_release.BUILDER) | {
                "kind": "starter", "configuration": "starter", "compile": {"status": "PASS"},
                "package": {"file": "built", "bytes": size, "sha256": digest, "sha256_after_reopen": digest},
                "metadata": {"status": "PASS"}, "stamp": {"status": "PASS"},
                "host": {"os": "Windows 11 (fixture)", "excel_build": "Version 2611 (build 1)",
                         "office_bitness": "64-bit"},
                "package_checks": {"status": "PASS", "checks": {
                    name: {"status": "PASS", "detail": "Fixture"} for name in check_release.STARTER_CHECKS}}}
        self.manual = {name: {"status": "PASS", "detail": "Fixture check"} for name in check_release.MANUAL}
        self.static = {"schema_version": 1, "status": "pass", "candidate_sha": self.sha, "dirty": False,
                       "mode": "committed",
                       "checks": [{"name": name, "exit_code": 0} for name in check_release.STATIC_CHECKS]}

    def common(self, tool: str) -> dict[str, Any]:
        return {"tool": tool, "candidate_sha": self.sha, "working_tree_clean": True, "result": "PASS",
                "reasons": []}

    def write_package(self, package: Path, changed: str = "", stamp: dict[str, str] | None = None,
                      ribbon: bool = True) -> None:
        """A minimal package as tools/Build-Addin.ps1 leaves it: the Ribbon parts as
        tools/build_ribbon_package.py copies them (optionally one changed), then the build stamp."""
        with zipfile.ZipFile(package, "w") as archive:
            archive.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/'
                             '2006/content-types"></Types>')
            archive.writestr("_rels/.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/'
                             '2006/relationships"></Relationships>')
            archive.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/'
                             'spreadsheetml/2006/main"/>')
            for name, data in SOURCES.items():
                if ribbon and name.startswith("src/ribbon/"):
                    part = "customUI/" + name[len("src/ribbon/"):]
                    archive.writestr(part, data + (b"changed" if part == changed else b""))
        values = {stamp_package.COMMIT: self.sha, stamp_package.VERSION: self.version,
                  stamp_package.BUILD_TIME: "2026-11-24T10:00:00Z"} | (stamp or {})
        stamp_package.stamp(package, values)

    def git(self, *args: str) -> str:
        return subprocess.run(["git", "-C", str(self.root), *args], check=True,
                              capture_output=True, text=True).stdout

    def args(self) -> argparse.Namespace:
        folders = {}
        for name, summary in self.summaries.items():
            folder = self.evidence / name
            folder.mkdir(parents=True, exist_ok=True)
            (folder / "summary.json").write_text(json.dumps(summary), encoding="utf-8")
            folders[name] = folder
        manual = self.evidence / "manual-checks.json"
        manual.write_text(json.dumps(self.manual))
        static = self.evidence / "static-checks.json"
        static.write_text(json.dumps(self.static))
        return argparse.Namespace(
            root=self.root, candidate_sha=self.sha, assets_dir=self.assets, static_report=static,
            source_standard=folders["source-standard"], source_ui_smoke=folders["source-ui_smoke"],
            addin_build=folders["xlam-build"], addin_run=folders["xlam-run"],
            demo_build=folders["xlsm-build"], demo_run=folders["xlsm-run"],
            starter_build=folders.get("starter-build"), manual=manual,
            title="Fixture release", refs=[9, 7, 9], evidence_issue=122,
            output_dir=self.evidence / "out")

    def assemble(self) -> dict[str, str]:
        return assemble_release.assemble(self.args())

    def rehash(self, host_name: str, name: str) -> None:
        """Record a rewritten package as built and tested, so only its content can fail."""
        data = (self.assets / name).read_bytes()
        digest, size = hashlib.sha256(data).hexdigest(), len(data)
        self.summaries[f"{host_name}-build"]["package"] |= {"bytes": size, "sha256": digest,
                                                            "sha256_after_reopen": digest}
        run = self.summaries.get(f"{host_name}-run")
        if run is not None:
            run["package"] |= {"bytes": size, "sha256": digest}
            for pack in run["packs"].values():
                pack["sha256_after"] = digest


class AssembleTests(AssembleFixture):
    # Complete input -----------------------------------------------------------

    def test_complete_input_gives_a_valid_record(self) -> None:
        files = self.assemble()
        record = json.loads(files["release-evidence.json"])
        self.assertEqual(json.loads(files["release-check.json"])["status"], "pass")
        self.assertEqual(check_release.validate(self.root, record, self.assets, self.static)["status"], "pass")
        xlam = next(asset for asset in record["assets"] if asset["host"] == "xlam")
        self.assertEqual(xlam["standard"], {"state": "PASS", "run": 20, "passed": 20, "failed": 0,
                                            "cleanup_failures": 0, "expected_run": 20, "suites": 2,
                                            "expected_suites": 2})
        self.assertEqual(xlam["ui_smoke"]["expected_suites"], 3)
        xlsm = next(asset for asset in record["assets"] if asset["host"] == "xlsm")
        self.assertEqual((xlsm["standard"]["run"], xlsm["standard"]["expected_run"]), (22, 22))
        self.assertEqual((xlsm["ui_smoke"]["run"], xlsm["ui_smoke"]["expected_run"]), (25, 25))
        self.assertEqual(xlam["environment"]["other_addins"], "none")
        self.assertEqual(record["documents"][0]["filename"], "DATETIMEPICKER-user-manual-v1.2.3.pdf")

    def test_manifest_binds_inputs_ribbon_parts_and_published_files(self) -> None:
        files = self.assemble()
        manifest = json.loads(files["release-manifest.json"])
        self.assertEqual((manifest["schema_version"], manifest["hash_algorithm"], manifest["candidate_sha"],
                          manifest["tag"], manifest["configuration"]),
                         (1, "sha256", self.sha, "v1.2.3", "packaged-hosts"))
        inputs = {item["path"]: item for item in manifest["inputs"]}
        self.assertNotIn(".github/workflows/other.yml", inputs)
        self.assertNotIn("CHANGELOG.md", inputs)
        for name, data in SOURCES.items():
            if name.startswith(".github/workflows/"):
                continue
            self.assertEqual((inputs[name]["sha256"], inputs[name]["size"]),
                             (hashlib.sha256(data).hexdigest(), len(data)), name)
        roles = {path: item["role"] for path, item in inputs.items()}
        self.assertEqual(roles["src/modules/M_DatePicker.bas"], "vbe-import")
        self.assertEqual(roles["src/forms/UF_DatePicker.frx"], "vbe-import")
        self.assertEqual(roles["src/addin/ThisWorkbook.cls"], "document-module")
        self.assertEqual(roles["src/ribbon/images/dp_today.png"], "package-part")
        self.assertEqual(inputs["src/ribbon/_rels/customUI.xml.rels"]["part"], "customUI/_rels/customUI.xml.rels")
        self.assertEqual(roles["tools/Build-Addin.ps1"], "tooling")
        self.assertEqual(roles[".github/scripts/check-ribbon-resources.py"], "tooling")
        self.assertEqual(roles["VERSION"], "other")
        assets = {item["role"]: item for item in manifest["assets"]}
        evidence = files["release-evidence.json"].encode("utf-8")
        self.assertEqual(assets["evidence"], {"role": "evidence", "filename": "release-evidence.json",
                                              "size": len(evidence),
                                              "sha256": hashlib.sha256(evidence).hexdigest()})
        self.assertEqual(assets["addin"]["sha256"], self.hashes["xlam"][0])
        self.assertEqual(assets["user-manual"]["filename"], "DATETIMEPICKER-user-manual-v1.2.3.pdf")
        self.assertTrue(json.loads(files["release-check.json"])["manifest_verified"])
        notes = files["release-notes.md"]
        manifest_hash = hashlib.sha256(files["release-manifest.json"].encode("utf-8")).hexdigest()
        self.assertIn(f"| `release-manifest.json` | {len(files['release-manifest.json'])} | `{manifest_hash}` |",
                      notes)
        self.assertIn(f"`{hashlib.sha256(evidence).hexdigest()}`", notes)

    def test_input_hashes_follow_the_candidate_attributes(self) -> None:
        expected = check_release.candidate_inputs(self.root, self.sha)
        (self.root / ".gitattributes").write_text("* -text\n")
        self.assertEqual(check_release.checkout_options(self.root, self.sha), [f"--attr-source={self.sha}"])
        self.assertEqual(check_release.candidate_inputs(self.root, self.sha), expected)

    def validate_with(self, files: dict[str, str], manifest: dict[str, Any] | None = None,
                      evidence: str | None = None) -> dict[str, Any]:
        record = json.loads(files["release-evidence.json"])
        return check_release.validate(
            self.root, record, self.assets, self.static,
            manifest=json.loads(files["release-manifest.json"]) if manifest is None else manifest,
            evidence=(files["release-evidence.json"] if evidence is None else evidence).encode("utf-8"))

    def test_changed_manifest_fails(self) -> None:
        files = self.assemble()
        self.assertTrue(self.validate_with(files)["manifest_verified"])
        manifest = json.loads(files["release-manifest.json"])
        manifest["inputs"][0]["sha256"] = "0" * 64
        with self.assertRaisesRegex(ValueError, "Manifest inputs differ .*: " + manifest["inputs"][0]["path"]):
            self.validate_with(files, manifest)
        manifest = json.loads(files["release-manifest.json"])
        manifest["inputs"].pop()
        with self.assertRaisesRegex(ValueError, "Manifest inputs differ"):
            self.validate_with(files, manifest)
        manifest = json.loads(files["release-manifest.json"])
        manifest["assets"][0]["sha256"] = "0" * 64
        with self.assertRaisesRegex(ValueError, "Manifest assets differ"):
            self.validate_with(files, manifest)
        manifest = json.loads(files["release-manifest.json"])
        manifest["note"] = "extra"
        with self.assertRaisesRegex(ValueError, "fields that differ"):
            self.validate_with(files, manifest)
        manifest = json.loads(files["release-manifest.json"])
        manifest["hash_algorithm"] = "sha1"
        with self.assertRaisesRegex(ValueError, "must use sha256"):
            self.validate_with(files, manifest)

    def test_evidence_bytes_must_be_the_hashed_file(self) -> None:
        files = self.assemble()
        with self.assertRaisesRegex(ValueError, "Manifest assets differ"):
            self.validate_with(files, evidence=files["release-evidence.json"].rstrip("\n"))
        record = json.loads(files["release-evidence.json"])
        record["manual"]["grid-ownership"]["detail"] = "Edited"
        with self.assertRaisesRegex(ValueError, "bytes are not this record"):
            self.validate_with(files, evidence=json.dumps(record))

    def test_changed_source_after_build_fails(self) -> None:
        files = self.assemble()
        (self.root / "src/modules/M_DatePicker.bas").write_bytes(b"changed\r\n")
        self.git("commit", "-qam", "changed after the build")
        later = self.git("rev-parse", "HEAD").strip()
        self.git("update-ref", "refs/remotes/origin/main", later)
        manifest = json.loads(files["release-manifest.json"])
        self.assertNotEqual(check_release.candidate_inputs(self.root, later), manifest["inputs"])
        self.summaries = {name: summary | {"candidate_sha": later} if "candidate_sha" in summary else summary
                          for name, summary in self.summaries.items()}
        # A new commit needs new builds: these packages carry the later commit's stamp.
        self.sha = later
        for host_name, name in (("xlam", "DATETIMEPICKER.v1.2.3.xlam"), ("xlsm", "DATETIMEPICKER-demo-v1.2.3.xlsm")):
            self.write_package(self.assets / name)
            self.rehash(host_name, name)
        self.static["candidate_sha"] = later
        args = self.args()
        args.candidate_sha = later
        args.output_dir = self.evidence / "later"
        built = assemble_release.assemble(args)
        self.assertNotEqual(json.loads(built["release-manifest.json"])["inputs"], manifest["inputs"])

    def test_packages_must_carry_the_ribbon_source(self) -> None:
        for host_name, name in (("xlam", "DATETIMEPICKER.v1.2.3.xlam"),
                                ("xlsm", "DATETIMEPICKER-demo-v1.2.3.xlsm")):
            with self.subTest(host_name):
                self.setUp()
                self.write_package(self.assets / name, changed="customUI/images/dp_today.png")
                self.rehash(host_name, name)
                with self.assertRaisesRegex(ValueError, rf"{name}: Ribbon parts \['customUI/images/dp_today.png'\]"):
                    self.assemble()

    def test_packages_must_carry_the_release_stamp(self) -> None:
        name = "DATETIMEPICKER-demo-v1.2.3.xlsm"
        for stamp, message in (({stamp_package.COMMIT: "0" * 40}, "stamped 000000000000 1.2.3, not"),
                               ({stamp_package.VERSION: "1.2.2"}, r"stamped \w+ 1\.2\.2, not \w+ 1\.2\.3")):
            with self.subTest(stamp=stamp):
                self.write_package(self.assets / name, stamp=stamp)
                self.rehash("xlsm", name)
                with self.assertRaisesRegex(ValueError, f"{name}: {message}"):
                    self.assemble()
        write_clean_package(self.assets / name)
        self.rehash("xlsm", name)
        with self.assertRaisesRegex(ValueError, f"{name}: Ribbon parts"):
            self.assemble()

    def test_unstamped_package_fails(self) -> None:
        name = "DATETIMEPICKER.v1.2.3.xlam"
        with zipfile.ZipFile(self.assets / name) as source:
            entries = {entry.filename: source.read(entry.filename) for entry in source.infolist()}
        with zipfile.ZipFile(self.assets / name, "w") as target:
            for part, data in entries.items():
                if part != stamp_package.CUSTOM_PART:
                    target.writestr(part, data)
        self.rehash("xlam", name)
        with self.assertRaisesRegex(ValueError, f"{name}: build stamp: .* has no docProps/custom.xml"):
            self.assemble()

    def test_build_without_stamp_fails(self) -> None:
        self.summaries["xlam-build"]["stamp"] = {"status": "FAIL"}
        with self.assertRaisesRegex(ValueError, "xlam build: the build stamp was not added"):
            self.assemble()

    def test_build_of_another_configuration_fails(self) -> None:
        self.summaries["xlam-build"]["configuration"] = "addin-without-demo"
        with self.assertRaisesRegex(ValueError, "xlam build: configuration 'addin-without-demo'"):
            self.assemble()

    def test_manifest_is_required_from_1_3_0(self) -> None:
        files = self.assemble()
        record = json.loads(files["release-evidence.json"])
        self.assertFalse(check_release.validate(self.root, record, self.assets, self.static)["manifest_verified"])
        with mock.patch.object(check_release, "MANIFEST_SINCE", (1, 2, 3)):
            with self.assertRaisesRegex(ValueError, "release-manifest.json is required from v1.2.3"):
                check_release.validate(self.root, record, self.assets, self.static)
            self.assertTrue(self.validate_with(files)["manifest_verified"])

    def test_validator_command_checks_the_manifest(self) -> None:
        files = self.assemble()
        folder = self.evidence / "cli"
        folder.mkdir(parents=True)
        for name in ("release-evidence.json", "release-manifest.json"):
            (folder / name).write_text(files[name], encoding="utf-8", newline="\n")
        static = folder / "static-checks.json"
        static.write_text(json.dumps(self.static))
        command = [sys.executable, str(Path(check_release.__file__)), "--root", str(self.root),
                   "--evidence", str(folder / "release-evidence.json"), "--assets-dir", str(self.assets),
                   "--static-report", str(static), "--manifest", str(folder / "release-manifest.json"),
                   "--output", str(folder / "check.json")]
        result = subprocess.run(command, capture_output=True, text=True, check=False)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertTrue(json.loads((folder / "check.json").read_text())["manifest_verified"])
        (folder / "release-evidence.json").write_text(files["release-evidence.json"] + "\n")
        result = subprocess.run(command, capture_output=True, text=True, check=False)
        self.assertEqual(result.returncode, 1)
        self.assertIn("Manifest assets differ", result.stdout)

    def test_manifest_can_be_written_for_a_record_filled_by_hand(self) -> None:
        files = self.assemble()
        folder = self.evidence / "by-hand"
        folder.mkdir(parents=True)
        evidence = folder / "release-evidence.json"
        evidence.write_text(files["release-evidence.json"], encoding="utf-8", newline="\n")
        output = folder / "release-manifest.json"
        command = [sys.executable, str(Path(check_release.__file__)), "--root", str(self.root),
                   "--evidence", str(evidence), "--assets-dir", str(self.assets), "--write-manifest", str(output)]
        result = subprocess.run(command, capture_output=True, text=True, check=False)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(output.read_text(encoding="utf-8"), files["release-manifest.json"])
        result = subprocess.run(command, capture_output=True, text=True, check=False)
        self.assertEqual(result.returncode, 1)
        self.assertIn("Refusing to overwrite", result.stdout)

    def test_tag_message_follows_the_template(self) -> None:
        self.assertEqual(self.assemble()["tag-message.txt"], (
            "v1.2.3 - Fixture release\n\n"
            f"Certified at {self.sha}.\n"
            "Embedded .xlsm: standard 22/22, UI smoke 25/25, Failed=0, CleanupFailures=0.\n"
            "Packaged .xlam: standard 20/20, UI smoke 23/23, Failed=0, CleanupFailures=0.\n"
            "Refs #7, #9.\n"
            "Deviations: none.\n"
            "Evidence: #122.\n"))

    def test_release_notes_carry_changes_hashes_and_results(self) -> None:
        notes = self.assemble()["release-notes.md"]
        self.assertIn("# v1.2.3 — Fixture release", notes)
        self.assertIn("Released 2026-11-24.", notes)
        self.assertIn(f"[the manual]({assemble_release.REPOSITORY_URL}/blob/v1.2.3/docs/USER_MANUAL.md)", notes)
        self.assertIn("[#5](https://example.invalid/5)", notes)
        self.assertNotIn("Older.", notes)
        self.assertNotIn("Unreleased", notes)
        for host_name in ("xlam", "xlsm"):
            self.assertIn(f"`{self.hashes[host_name][0]}`", notes)
        self.assertIn("| Add-in `.xlam` | With UI smoke | 23/23 | 3/3 | 0 | 0 |", notes)
        self.assertIn(f"{assemble_release.REPOSITORY_URL}/compare/v1.2.2...v1.2.3", notes)

    def test_accepted_gap_is_a_deviation(self) -> None:
        self.manual["grid-ownership"] = {"status": "NOT RUN", "detail": "Two workbooks not available",
                                         "accepted_by": "Maintainer"}
        files = self.assemble()
        self.assertEqual(json.loads(files["release-check.json"])["status"], "pass_with_limitations")
        self.assertIn("Deviations: grid-ownership not run (Two workbooks not available; accepted by Maintainer).",
                      files["tag-message.txt"])

    # Incomplete input ---------------------------------------------------------

    def test_missing_evidence_folder_fails(self) -> None:
        args = self.args()
        args.demo_run = self.evidence / "absent"
        with self.assertRaisesRegex(ValueError, "xlsm package run: .* not found"):
            assemble_release.assemble(args)

    def test_missing_pdf_fails(self) -> None:
        (self.assets / "DATETIMEPICKER-user-manual-v1.2.3.pdf").unlink()
        with self.assertRaisesRegex(ValueError, "user-manual"):
            self.assemble()

    def test_incomplete_suites_fail(self) -> None:
        packs = self.summaries["xlam-run"]["packs"]
        packs["ui_smoke"]["harness"]["suites_completed"] = 2
        with self.assertRaisesRegex(ValueError, "2 of 3 suites completed"):
            self.assemble()

    def test_only_the_pass_state_is_accepted(self) -> None:
        # The gate is State == PASS, not a list of failure states: the named
        # states, a state added later and near misses all block (#15).
        states = ("FAIL", "FAIL_CLEANUP", "FAIL_DIRTY_START", "INCOMPLETE_SKIPPED",
                  "FAIL_STATE_ADDED_LATER", "pass", "PASS ", "", None)
        for place in ("source-ui_smoke", "xlam-run"):
            for state in states:
                with self.subTest(place=place, state=state):
                    original = copy.deepcopy(self.summaries[place])
                    target = (self.summaries[place]["harness"] if place.startswith("source-")
                              else self.summaries[place]["packs"]["standard"]["harness"])
                    target["state"] = state
                    with self.assertRaisesRegex(ValueError, "state"):
                        self.assemble()
                    self.summaries[place] = original

    def test_validator_accepts_only_the_pass_state(self) -> None:
        record = json.loads(self.assemble()["release-evidence.json"])
        for state in ("FAIL", "FAIL_CLEANUP", "FAIL_DIRTY_START", "INCOMPLETE_SKIPPED",
                      "FAIL_STATE_ADDED_LATER", "pass", None):
            with self.subTest(state=state):
                changed = copy.deepcopy(record)
                changed["assets"][0]["ui_smoke"]["state"] = state
                with self.assertRaisesRegex(ValueError, "did not PASS"):
                    check_release.validate(self.root, changed, self.assets, self.static)
        changed = copy.deepcopy(record)
        del changed["assets"][1]["ui_smoke"]
        with self.assertRaisesRegex(ValueError, "ui_smoke result required"):
            check_release.validate(self.root, changed, self.assets, self.static)

    def test_unanswered_manual_check_fails(self) -> None:
        del self.manual["clock-lifecycle"]
        with self.assertRaisesRegex(ValueError, "expected exactly"):
            self.assemble()
        self.manual["clock-lifecycle"] = {"status": "NOT RUN", "detail": "Not done"}
        with self.assertRaisesRegex(ValueError, "accepted"):
            self.assemble()

    def test_unknown_environment_fails(self) -> None:
        self.summaries["xlsm-run"]["host"]["excel_build"] = "unknown"
        with self.assertRaisesRegex(ValueError, "excel is unknown"):
            self.assemble()

    # Inconsistent input -------------------------------------------------------

    def test_package_totals_must_equal_the_source_run(self) -> None:
        self.summaries["source-standard"]["harness"] = harness("standard", run=21)
        with self.assertRaisesRegex(ValueError, "incomplete"):
            self.assemble()

    def test_demo_package_must_run_its_demo_only_assertions(self) -> None:
        self.summaries["xlsm-run"]["packs"]["standard"]["harness"] = harness("standard")
        with self.assertRaisesRegex(ValueError, "xlsm: standard is failed, incomplete"):
            self.assemble()

    def test_addin_package_has_no_demo_only_assertions(self) -> None:
        extra = harness("ui_smoke", run=TOTALS["ui_smoke"] + DEMO_ONLY)
        self.summaries["xlam-run"]["packs"]["ui_smoke"]["harness"] = extra
        with self.assertRaisesRegex(ValueError, "xlam: ui_smoke is failed, incomplete"):
            self.assemble()

    def commit_integrations(self, source: str) -> str:
        (self.root / "test" / "M_cDP_TestIntegrations.bas").write_bytes(source.encode("ascii"))
        self.git("commit", "-qam", "integrations")
        return self.git("rev-parse", "HEAD").strip()

    def test_demo_only_assertions_are_counted_at_the_candidate(self) -> None:
        self.assertEqual(assemble_release.demo_only_assertions(self.root, self.sha), DEMO_ONLY)

    def test_missing_demo_only_section_fails(self) -> None:
        sha = self.commit_integrations(INTEGRATIONS.replace("RIBBON DEMO TOGGLES", "RIBBON DEMO FLIPS"))
        with self.assertRaisesRegex(ValueError, "expected one section"):
            assemble_release.demo_only_assertions(self.root, sha)

    def test_demo_only_section_without_assertion_fails(self) -> None:
        sha = self.commit_integrations(INTEGRATIONS.replace("        TST_DP_Assert", "        TST_DP_Record"))
        with self.assertRaisesRegex(ValueError, "has no assertion"):
            assemble_release.demo_only_assertions(self.root, sha)

    def test_demo_only_section_with_a_loop_fails(self) -> None:
        sha = self.commit_integrations(INTEGRATIONS.replace(
            "    'Toggle once and back\r\n", "    'Toggle once and back\r\n        For Index = 1 To 2\r\n"))
        with self.assertRaisesRegex(ValueError, "has a loop"):
            assemble_release.demo_only_assertions(self.root, sha)

    def test_suites_must_match_the_harness_source(self) -> None:
        self.summaries["source-ui_smoke"]["harness"] = harness("ui_smoke", suites=4)
        with self.assertRaisesRegex(ValueError, "4 suites dispatched, the harness has 3"):
            self.assemble()

    def test_suite_registry_needs_one_ui_smoke_registration(self) -> None:
        source = REGISTRY.replace('"UISmoke", TST_DP_SUITE_UISMOKE', '"UISmoke", TST_DP_SUITE_CORE')
        (self.root / "test" / "M_cDP_TestSupport.bas").write_bytes(source.encode("ascii"))
        self.git("commit", "-qam", "no smoke")
        with self.assertRaisesRegex(ValueError, "only UI smoke registration"):
            assemble_release.expected_suites(self.root, self.git("rev-parse", "HEAD").strip())

    def test_suite_registry_rejects_a_repeated_name(self) -> None:
        source = REGISTRY.replace('"DemoBuilder"', '"Environment"')
        (self.root / "test" / "M_cDP_TestSupport.bas").write_bytes(source.encode("ascii"))
        self.git("commit", "-qam", "repeated")
        with self.assertRaisesRegex(ValueError, "distinct names"):
            assemble_release.expected_suites(self.root, self.git("rev-parse", "HEAD").strip())

    def test_package_suites_must_match_the_harness_source(self) -> None:
        self.summaries["xlsm-run"]["packs"]["ui_smoke"]["harness"] = harness("ui_smoke", suites=4)
        with self.assertRaisesRegex(ValueError, "incomplete"):
            self.assemble()

    def test_package_changed_after_reopening_fails(self) -> None:
        self.summaries["xlam-build"]["package"]["sha256_after_reopen"] = "d" * 64
        with self.assertRaisesRegex(ValueError, "changed after reopening"):
            self.assemble()

    def test_another_candidate_fails(self) -> None:
        self.summaries["xlsm-build"]["candidate_sha"] = "0" * 40
        with self.assertRaisesRegex(ValueError, "xlsm build: candidate"):
            self.assemble()

    def test_dirty_or_failed_run_fails(self) -> None:
        original = copy.deepcopy(self.summaries["xlam-run"])
        self.summaries["xlam-run"]["working_tree_clean"] = False
        with self.assertRaisesRegex(ValueError, "not clean"):
            self.assemble()
        self.summaries["xlam-run"] = original
        self.summaries["xlam-run"]["result"] = "FAIL"
        self.summaries["xlam-run"]["reasons"] = ["Pack standard: compile FAIL"]
        with self.assertRaisesRegex(ValueError, "compile FAIL"):
            self.assemble()

    def test_tested_package_must_be_the_asset(self) -> None:
        self.summaries["xlam-run"]["package"]["sha256"] = "f" * 64
        with self.assertRaisesRegex(ValueError, "tested package is not"):
            self.assemble()
        self.summaries["xlam-run"]["package"]["sha256"] = self.hashes["xlam"][0]
        write_clean_package(self.assets / "DATETIMEPICKER.v1.2.3.xlam", creator="Someone")
        with self.assertRaisesRegex(ValueError, "built package is not"):
            self.assemble()

    def test_package_changed_during_a_pack_fails(self) -> None:
        self.summaries["xlsm-run"]["packs"]["standard"]["sha256_after"] = "e" * 64
        with self.assertRaisesRegex(ValueError, "changed during the pack"):
            self.assemble()

    def test_wrong_builder_fails(self) -> None:
        self.summaries["xlsm-build"]["kind"] = "addin"
        with self.assertRaisesRegex(ValueError, "xlsm build: built a 'addin' package"):
            self.assemble()
        self.summaries["xlsm-build"]["kind"] = "demo"
        self.summaries["xlsm-build"]["tool"] = assemble_release.CERTIFY
        with self.assertRaisesRegex(ValueError, "xlsm build: written by"):
            self.assemble()

    # Command line -------------------------------------------------------------

    def test_existing_output_is_never_overwritten(self) -> None:
        args = self.args()
        args.output_dir.mkdir()
        (args.output_dir / "release-evidence.json").write_text("{}")
        argv = ["--root", str(args.root), "--candidate-sha", self.sha, "--assets-dir", str(self.assets),
                "--static-report", str(args.static_report), "--source-standard", str(args.source_standard),
                "--source-ui-smoke", str(args.source_ui_smoke), "--addin-build", str(args.addin_build),
                "--addin-run", str(args.addin_run), "--demo-build", str(args.demo_build),
                "--demo-run", str(args.demo_run), "--manual", str(args.manual), "--title", "Fixture",
                "--evidence-issue", "122", "--output-dir", str(args.output_dir)]
        script = Path(assemble_release.__file__)
        result = subprocess.run([sys.executable, str(script), *argv], capture_output=True, text=True, check=False)
        self.assertEqual(result.returncode, 1)
        self.assertIn("is not empty", result.stdout)
        (args.output_dir / "release-evidence.json").unlink()
        result = subprocess.run([sys.executable, str(script), *argv], capture_output=True, text=True, check=False)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(sorted(p.name for p in args.output_dir.iterdir()), sorted(assemble_release.OUTPUTS))


class StarterReleaseTests(AssembleFixture):
    """The starter workbook of #338, published from v1.4.0."""

    version = "1.4.0"
    name = "DATETIMEPICKER-starter-v1.4.0.xlsm"

    def validate_record(self, files: dict[str, str], record: dict[str, Any]) -> dict[str, Any]:
        with mock.patch.object(check_release, "MANIFEST_SINCE", (9, 0, 0)):
            return check_release.validate(self.root, record, self.assets, self.static)

    def test_the_record_carries_the_starter_checks(self) -> None:
        files = self.assemble()
        record = json.loads(files["release-evidence.json"])
        starter = next(asset for asset in record["assets"] if asset["host"] == "starter")
        self.assertEqual(starter["filename"], self.name)
        self.assertEqual((starter["sha256"], starter["size"]), self.hashes["starter"])
        self.assertEqual(starter["package_checks"], {name: "PASS" for name in check_release.STARTER_CHECKS})
        self.assertEqual(set(starter["environment"]), set(check_release.STARTER_ENVIRONMENT))
        self.assertNotIn("standard", starter)
        self.assertEqual(json.loads(files["release-check.json"])["status"], "pass")
        self.assertIn("Starter .xlsm: package checks 6/6.\n", files["tag-message.txt"])
        notes = files["release-notes.md"]
        self.assertIn(f"| `{self.name}` | {starter['size']} | `{starter['sha256']}` |", notes)
        self.assertIn("passed 6 automated checks: `starts_on_open`, ", notes)
        self.assertIn("of the Ribbon parts inside the add-in and the demo workbook, and of every file", notes)

    def test_the_manifest_binds_the_starter(self) -> None:
        manifest = json.loads(self.assemble()["release-manifest.json"])
        asset = next(item for item in manifest["assets"] if item["role"] == "starter")
        self.assertEqual((asset["filename"], asset["sha256"]), (self.name, self.hashes["starter"][0]))
        roles = {item["path"]: item["role"] for item in manifest["inputs"]}
        self.assertEqual(roles["src/starter/ThisWorkbook.cls"], "document-module")
        self.assertEqual(roles["src/addin/ThisWorkbook.cls"], "document-module")
        earlier = {item["path"]: item["role"] for item in check_release.candidate_inputs(self.root, self.sha)}
        self.assertEqual(earlier["src/starter/ThisWorkbook.cls"], "other")

    def test_a_release_without_the_starter_fails(self) -> None:
        files = self.assemble()
        args = self.args()
        args.starter_build = None
        with self.assertRaisesRegex(ValueError, "v1.4.0 publishes a starter workbook"):
            assemble_release.assemble(args)
        record = json.loads(files["release-evidence.json"])
        record["assets"] = [asset for asset in record["assets"] if asset["host"] != "starter"]
        with self.assertRaisesRegex(ValueError, "Exactly 3 package records"):
            self.validate_record(files, record)
        (self.assets / self.name).unlink()
        with self.assertRaisesRegex(ValueError, "starter: .* is missing or a symlink"):
            self.assemble()

    def test_earlier_versions_have_no_starter(self) -> None:
        self.assertEqual(set(check_release.package_names("1.3.9")), {"xlam", "xlsm"})
        self.assertEqual(check_release.package_names("1.4.0")["starter"], self.name)

    def test_every_starter_check_must_pass(self) -> None:
        files = self.assemble()
        for name in check_release.STARTER_CHECKS:
            with self.subTest(check=name):
                checks = self.summaries["starter-build"]["package_checks"]["checks"]
                checks[name]["status"] = "FAIL"
                with self.assertRaisesRegex(ValueError, f"starter: package checks did not PASS: {name}"):
                    self.assemble()
                removed = checks.pop(name)
                with self.assertRaisesRegex(ValueError, "starter build: package checks"):
                    self.assemble()
                checks[name] = removed | {"status": "PASS"}
                record = json.loads(files["release-evidence.json"])
                starter = next(asset for asset in record["assets"] if asset["host"] == "starter")
                del starter["package_checks"][name]
                with self.assertRaisesRegex(ValueError, "must record exactly"):
                    self.validate_record(files, record)

    def test_the_starter_cannot_claim_a_regression_pack(self) -> None:
        files = self.assemble()
        record = json.loads(files["release-evidence.json"])
        starter = next(asset for asset in record["assets"] if asset["host"] == "starter")
        starter["standard"] = record["assets"][0]["standard"]
        with self.assertRaisesRegex(ValueError, "cannot record a pack"):
            self.validate_record(files, record)

    def test_the_starter_must_be_the_build_of_its_configuration(self) -> None:
        for field, value, message in (("configuration", "packaged-hosts",
                                       "configuration 'packaged-hosts', not starter"),
                                      ("kind", "demo", "built a 'demo' package, not starter"),
                                      ("compile", {"status": "FAIL"}, "compile did not pass"),
                                      ("result", "FAIL", "result 'FAIL'")):
            with self.subTest(field=field):
                original = self.summaries["starter-build"][field]
                self.summaries["starter-build"][field] = value
                with self.assertRaisesRegex(ValueError, f"starter build: {message}"):
                    self.assemble()
                self.summaries["starter-build"][field] = original

    def test_the_starter_has_no_ribbon_part(self) -> None:
        self.write_package(self.assets / self.name)
        self.rehash("starter", self.name)
        with self.assertRaisesRegex(ValueError, f"{self.name}: the starter workbook must have no Ribbon part"):
            self.assemble()

    def test_the_starter_carries_the_release_stamp(self) -> None:
        self.write_package(self.assets / self.name, stamp={stamp_package.COMMIT: "0" * 40}, ribbon=False)
        self.rehash("starter", self.name)
        with self.assertRaisesRegex(ValueError, f"{self.name}: stamped 000000000000"):
            self.assemble()

    def test_the_starter_configuration_is_production_source_alone(self) -> None:
        for change, message in (({"modules": PROJECTS["configurations"]["packaged-hosts"]["modules"]},
                                 "must list exactly the src/ modules"),
                                ({"ribbon": "src/ribbon/customUI.xml"}, "and no Ribbon"),
                                ({"document_modules": []}, "needs a tracked document module")):
            with self.subTest(change=change):
                projects = copy.deepcopy(PROJECTS)
                projects["configurations"]["starter"] |= change
                (self.root / "tools/vba-projects.json").write_text(json.dumps(projects))
                self.git("commit", "-qam", "configuration")
                with self.assertRaisesRegex(ValueError, message):
                    check_release.candidate_inputs(self.root, self.git("rev-parse", "HEAD").strip(), starter=True)

    def test_a_prepared_record_lists_the_starter_as_not_run(self) -> None:
        record = check_release.prepare(self.root, self.sha, self.assets)
        starter = next(asset for asset in record["assets"] if asset["host"] == "starter")
        self.assertEqual(starter["package_checks"], {name: "NOT RUN" for name in check_release.STARTER_CHECKS})
        self.assertNotIn("standard", starter)


if __name__ == "__main__":
    unittest.main()
