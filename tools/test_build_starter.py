"""Guard the starter workbook build: tools/Build-Addin.ps1 -Starter (#338).

PowerShell and Excel do not run in CI, so the script, the tracked ThisWorkbook
code and the configuration are read as text here.
"""
import json
import re
import unittest
from pathlib import Path

import check_release
from test_build_demo import code_lines, vba_constant, vba_procedure

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "tools" / "Build-Addin.ps1"
LAUNCHER = ROOT / "tools" / "Build-Starter.cmd"
WORKBOOK_MODULE = ROOT / "src" / "starter" / "ThisWorkbook.cls"
README = ROOT / "README.md"
PROJECTS = ROOT / "tools" / "vba-projects.json"
REGISTRY = ROOT / "src" / "modules" / "M_DP_Registry.bas"
MENU = ROOT / "src" / "modules" / "M_DP_ContextMenu.bas"


def statements(procedure: str) -> list[str]:
    """The code lines of a VBA procedure, without comments and indentation."""
    lines = [line.strip() for line in procedure.splitlines()[1:-1]]
    return [line for line in lines if line and not line.startswith("'")]


class StarterBuildTests(unittest.TestCase):
    def setUp(self) -> None:
        self.code = "\n".join(code_lines(SCRIPT.read_text(encoding="ascii")))
        self.workbook = WORKBOOK_MODULE.read_text(encoding="ascii").replace("\r\n", "\n")
        start = self.code.index("    if ($Starter) {\n        $caption =")
        self.content = self.code[start:self.code.index("    $workbook.SaveAs(", start)]
        start = self.code.index("    if ($Starter) {\n        $probe = $null")
        self.closing = self.code[start:self.code.index('-Label "Check"', start)]

    def test_configuration_is_production_source_alone(self) -> None:
        configurations = json.loads(PROJECTS.read_text(encoding="utf-8"))["configurations"]
        starter = configurations["starter"]
        self.assertEqual(starter["modules"],
                         [name for name in configurations["packaged-hosts"]["modules"] if name.startswith("src/")])
        self.assertEqual(starter["modules"], configurations["embedded-minimum"]["modules"])
        self.assertEqual(starter["document_modules"], ["src/starter/ThisWorkbook.cls"])
        self.assertNotIn("ribbon", starter)
        self.assertIn('$Configuration = $(if ($Starter) { "starter" } else { "packaged-hosts" })', self.code)

    def test_workbook_code_calls_only_the_documented_procedures(self) -> None:
        # The starter has no demo module, and its code is what README documents.
        calls = set()
        for name in re.findall(r"^Private Sub (\w+)\(", self.workbook, flags=re.M):
            body = statements(vba_procedure(self.workbook, f"Private Sub {name}("))
            calls |= {line for line in body if re.fullmatch(r"(?:DP|M)_\w+", line)}
        self.assertEqual(calls, {"DP_Start", "DP_Stop", "DP_Close", "M_GridIcon_PurgeAll"})
        readme = README.read_text(encoding="utf-8")
        for handler in ("Workbook_Open", "Workbook_BeforeClose", "Workbook_BeforeSave", "Workbook_BeforePrint"):
            with self.subTest(handler=handler):
                self.assertIn(f"Private Sub {handler}(", self.workbook)
                self.assertIn(f"Private Sub {handler}(", readme)
        self.assertIn("DP_Start", statements(vba_procedure(self.workbook, "Private Sub Workbook_Open()")))
        self.assertIn("DP_Stop", statements(vba_procedure(self.workbook, "Private Sub Workbook_BeforeClose(")))

    def test_one_sheet_is_left_and_only_empty_sheets_are_removed(self) -> None:
        self.assertIn("[int]$excel.WorksheetFunction.CountA($sheet.Cells) -ne 0 -or [int]$sheet.Shapes.Count -ne 0",
                      self.content)
        self.assertLess(self.content.index("is not empty"), self.content.index("$sheet.Delete()"))
        self.assertIn("$sheets.Count -ne 1 -or $sheets[0].name -ne $starterSheetName", self.content)
        self.assertLess(self.content.index('$summary.starter_content.status = "FAIL"'),
                        self.content.index('$summary.starter_content.status = "PASS"'))
        self.assertIn('if ($Starter -and $summary.starter_content.status -ne "PASS")', self.code)

    def test_note_links_to_existing_documents(self) -> None:
        start = self.code.index("function Write-StarterSheet {")
        note = self.code[start:self.code.index("function Set-PackageCheck {", start)]
        targets = re.findall(r'"/blob/main/([^"]+)"', note)
        self.assertEqual(targets, ["docs/USER_MANUAL.md", "README.md", "CHANGELOG.md"])
        for target in targets:
            self.assertTrue((ROOT / target).is_file(), target)
        self.assertIn('if ([string]$dateCell.Text -ne "2026-01-01") {', note)
        self.assertLess(note.index("$dateCell.Text -ne"), note.index("$dateCell.ClearContents()"))

    def test_date_format_uses_the_letters_of_the_running_excel(self) -> None:
        start = self.code.index("function Write-StarterSheet {")
        note = self.code[start:self.code.index("function Set-PackageCheck {", start)]
        for name, value in (("xlYearCode", 19), ("xlMonthCode", 20), ("xlDayCode", 21)):
            self.assertIn(f"${name} = {value}\n", self.code)
            self.assertIn(f"$script:{name}", note)
        self.assertIn("$Sheet.Application.International($_)", note)
        self.assertIn("$dateCell.NumberFormatLocal = $dateFormat", note)
        self.assertNotRegex(note, r"\.NumberFormat\s*=")

    def test_checks_are_those_the_release_requires(self) -> None:
        expected = ", ".join(f'"{name}"' for name in check_release.STARTER_CHECKS)
        self.assertIn(f"    $expectedChecks = @({expected})", self.code)
        for name in check_release.STARTER_CHECKS:
            with self.subTest(check=name):
                self.assertIn(f'Set-PackageCheck "{name}"', self.code)

    def test_start_is_read_before_any_macro_runs(self) -> None:
        opened = self.code.index("$addin = $excel.Workbooks.Open($packagePath, 0, $true)")
        read = self.code.index('$excel.Run($qualifiedPackage + "M_Registry_ReadText")')
        self.assertLess(opened, read)
        self.assertNotIn("$excel.Run(", self.code[opened:read])
        self.assertLess(read, self.code.index('$excel.Run($qualifiedPackage + "DP_Show")'))

    def test_close_runs_with_events_and_is_checked_afterwards(self) -> None:
        close = self.closing.index("$addin.Close($false)")
        events_off = self.closing.index("$excel.EnableEvents = $false")
        self.assertLess(close, self.closing.index("CommandBars.FindControl("))
        self.assertLess(close, events_off)
        self.assertLess(events_off, self.closing.index("$probe = $excel.Workbooks.Open($packagePath, 0, $true)"))
        self.assertIn("if ($running.Length -ne 0) {", self.closing)
        # Another workbook is open first and stays open, so Excel itself goes on.
        blank = self.code.index("    if ($Starter) {\n        $blank = $excel.Workbooks.Add()")
        self.assertLess(blank, self.code.index("$addin = $excel.Workbooks.Open($packagePath, 0, $true)"))

    def test_names_agree_with_the_vba(self) -> None:
        menu = MENU.read_text(encoding="cp1252")
        self.assertIn(f'$contextMenuTag = "{vba_constant(menu, "DP_CONTEXT_MENU_TAG")}"', self.code)
        registry = REGISTRY.read_text(encoding="cp1252").replace("\r\n", "\n")
        self.assertRegex(registry, r"(?m)^Public Function M_Registry_ReadText\(\) As String$")
        kind = re.search(r'Public Const DP_REGISTRY_KIND_WORKBOOK\s+As String = "(\w+)"', registry)
        assert kind is not None
        self.assertIn(f"-match ('\\|{kind.group(1)}\\|' + [regex]::Escape([string]$addin.Name) + '(/|$)')", self.code)

    def test_a_package_without_ribbon_is_not_injected(self) -> None:
        self.assertIn("    if ($hasRibbon) {\n        $injector =", self.code)
        self.assertIn('if ($hasRibbon -and $summary.ribbon_injection.status -ne "PASS")', self.code)
        self.assertIn("if ($RibbonCheck -and $Starter) {", self.code)
        self.assertIn("if ($Demo -and $Starter) {", self.code)

    def test_launcher_passes_starter_and_never_waits(self) -> None:
        launcher = LAUNCHER.read_text(encoding="ascii")
        self.assertIn('-File "%SCRIPT%" -Starter %*', launcher)
        self.assertIn('set "SCRIPT=%~dp0Build-Addin.ps1"', launcher)
        self.assertNotIn("pause", launcher)


if __name__ == "__main__":
    unittest.main()
