"""Guard the demo workbook build: tools/Build-Addin.ps1 -Demo and demo/M_DP_DEMO.bas (#222).

The script calls one tracked VBA entry point by name and then checks the sheets
that entry point leaves. Both sides are read as text here, because PowerShell
and Excel do not run in CI.
"""
import re
import unittest
from pathlib import Path

import assemble_release

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "tools" / "Build-Addin.ps1"
DEMO = ROOT / "demo" / "M_DP_DEMO.bas"
RUNTIME = ROOT / "src" / "modules" / "M_DP_Core.bas"
SHARED = ROOT / "src" / "modules" / "M_DP_Shared.bas"
FACADE = ROOT / "src" / "modules" / "M_DatePicker.bas"
WORKBOOK_MODULE = ROOT / "src" / "addin" / "ThisWorkbook.cls"
DEMO_TESTS = ROOT / "demo" / "test" / "M_DEMO_TEST.bas"
LAUNCHER = ROOT / "tools" / "Build-Demo.cmd"
LAUNCHERS = (LAUNCHER, ROOT / "tools" / "Build-Addin.cmd")


def code_lines(text: str) -> list[str]:
    """Return the script's lines without the comment-based help and comments."""
    text = re.sub(r"<#.*?#>", "", text, flags=re.S)
    return [line for line in text.splitlines() if not line.lstrip().startswith("#")]


def vba_constant(text: str, name: str) -> str:
    match = re.search(rf'Private Const {name}\s+As String = "([^"]*)"', text)
    if match is None:
        raise AssertionError(f"{name} not found")
    return match.group(1)


def vba_procedure(text: str, header: str) -> str:
    start = text.index(header)
    end = re.search(r"^End (Sub|Function)$", text[start:], flags=re.M)
    if end is None:
        raise AssertionError(f"{header} has no end")
    return text[start:start + end.end()]


class DemoBuildTests(unittest.TestCase):
    def setUp(self) -> None:
        self.code = "\n".join(code_lines(SCRIPT.read_text(encoding="ascii")))
        self.demo = DEMO.read_text(encoding="ascii").replace("\r\n", "\n")
        self.runtime = RUNTIME.read_text(encoding="cp1252").replace("\r\n", "\n")
        start = self.code.index("    if ($Demo) {\n        $caption =")
        self.content = self.code[start:self.code.index("    if ($Starter) {", start)]

    def test_entry_point_exists_and_never_raises(self) -> None:
        self.assertIn('$excel.Run($qualified + "DP_Demo_PrepareReleaseWorkbook", $caption, $version, $sha)',
                      self.content)
        body = vba_procedure(self.demo, "Public Function DP_Demo_PrepareReleaseWorkbook(")
        self.assertIn("On Error GoTo Failed", body)
        self.assertIn('DP_Demo_PrepareReleaseWorkbook = "OK"', body)
        self.assertIn('DP_Demo_PrepareReleaseWorkbook = "ERROR " & VBA.CStr(Err.Number) & ": " & Err.Description', body)
        self.assertNotIn("Err.Raise", body)
        self.assertIn('if ($result -ne "OK") {', self.content)

    def test_sheet_names_agree(self) -> None:
        self.assertEqual(vba_constant(self.demo, "DEMO_SHEET_NAME"), vba_constant(self.runtime, "DP_DEMO_SHEET_NAME"))
        self.assertIn(f'$demoSheetName = "{vba_constant(self.demo, "DEMO_SHEET_NAME")}"', self.code)
        self.assertIn(f'$startSheetName = "{vba_constant(self.demo, "START_SHEET_NAME")}"', self.code)

    def test_opening_state_is_checked(self) -> None:
        body = vba_procedure(self.demo, "Public Function DP_Demo_PrepareReleaseWorkbook(")
        self.assertIn("Wb.Worksheets(DEMO_SHEET_NAME).Visible = xlSheetVeryHidden", body)
        self.assertIn("$sheets[0].name -eq $startSheetName -and $sheets[0].visible -eq -1", self.content)
        self.assertIn("$sheets[1].name -eq $demoSheetName -and $sheets[1].visible -eq $xlSheetVeryHidden", self.content)
        start = vba_procedure(self.demo, "Public Sub DP_Demo_CreateStartSheet(")
        self.assertIn("WS.Move Before:=Wb.Worksheets(1)", start)

    def test_release_cover_carries_build_identity_and_notice(self) -> None:
        # #312: the release build passes the version and commit, and only the
        # release workbook gets the macro notice.
        body = vba_procedure(self.demo, "Public Function DP_Demo_PrepareReleaseWorkbook(")
        self.assertIn("DP_Demo_CreateStartSheet Wb, BuildCaption, Version, SourceCommit, True", body)
        start = vba_procedure(self.demo, "Public Sub DP_Demo_CreateStartSheet(")
        self.assertIn("Optional ByVal IsReleaseWorkbook As Boolean = False)", start)
        self.assertIn("DP_Demo_WriteCoverNotice WS, IsReleaseWorkbook", start)

    def test_notice_name_agrees(self) -> None:
        # The demo module names the notice cell; M_DP_Core finds it by that name.
        self.assertEqual(vba_constant(self.demo, "START_NOTICE_NAME"),
                         vba_constant(self.runtime, "DP_DEMO_MACRO_NOTICE_NAME"))
        # The demo module names the cover area; M_DP_Core fits the zoom to it.
        self.assertEqual(vba_constant(self.demo, "START_COVER_AREA_NAME"),
                         vba_constant(self.runtime, "DP_DEMO_COVER_AREA_NAME"))

    def test_notice_is_hidden_at_open_and_shown_in_saved_files(self) -> None:
        workbook = WORKBOOK_MODULE.read_text(encoding="ascii").replace("\r\n", "\n")
        for header, visible in (("Private Sub Workbook_Open()", "False"),
                                ("Private Sub Workbook_BeforeSave(", "True"),
                                ("Private Sub Workbook_AfterSave(", "False")):
            with self.subTest(handler=header):
                self.assertIn(f"M_DemoSheet_SetMacroNotice ThisWorkbook, {visible}", vba_procedure(workbook, header))
        notice = vba_procedure(self.runtime, "Public Sub M_DemoSheet_SetMacroNotice(")
        saved = notice.index("WasSaved = HostBook.Saved")
        self.assertLess(saved, notice.index("NoticeCell.EntireRow.Hidden = Not IsVisible"))
        self.assertLess(notice.index("NoticeCell.EntireRow.Hidden = Not IsVisible"),
                        notice.index("HostBook.Saved = WasSaved"))

    def test_cover_is_fitted_to_the_window_after_the_notice_is_hidden(self) -> None:
        workbook = WORKBOOK_MODULE.read_text(encoding="ascii").replace("\r\n", "\n")
        opening = vba_procedure(workbook, "Private Sub Workbook_Open()")
        self.assertLess(opening.index("M_DemoSheet_SetMacroNotice ThisWorkbook, False"),
                        opening.index("M_DemoSheet_FitStartSheet ThisWorkbook"))
        fit = vba_procedure(self.runtime, "Public Sub M_DemoSheet_FitStartSheet(")
        self.assertLess(fit.index("WasSaved = HostBook.Saved"), fit.index("FitWindow.Zoom = True"))
        self.assertLess(fit.index("FitWindow.Zoom = True"), fit.index("HostBook.Saved = WasSaved"))

    def test_cover_runs_past_the_window(self) -> None:
        # #368: hidden rows or columns appear as a grey area beside the cover.
        start = vba_procedure(self.demo, "Public Sub DP_Demo_CreateStartSheet(")
        template = start.index("DEMO_Sheet_BuildTemplate _")
        for statement in ("WS.Rows.Hidden = False", "WS.Columns.Hidden = False"):
            with self.subTest(statement=statement):
                self.assertLess(template, start.index(statement))
        # The notice covers row 4 of the mosaic, so the mosaic is painted first.
        self.assertLess(start.index("DP_Demo_PaintCoverMosaic WS"), start.index("DP_Demo_WriteCoverNotice WS"))

    def test_every_private_demo_test_procedure_is_called(self) -> None:
        # A private case that no suite calls never runs, and the run still passes (#312).
        text = DEMO_TESTS.read_text(encoding="ascii").replace("\r\n", "\n")
        code = [re.sub(r'"[^"]*"', '""', line) for line in text.splitlines()
                if not line.lstrip().startswith("'")]
        for name in re.findall(r"^Private (?:Sub|Function) (\w+)\(", text, flags=re.M):
            with self.subTest(procedure=name):
                calls = [line for line in code
                         if re.search(rf"\b{name}\b", line)
                         and not re.match(rf"\s*Private (?:Sub|Function) {name}\(", line)
                         and not re.match(rf"\s*{name} = ", line)]
                self.assertTrue(calls, f"{name} is never called")

    def test_template_case_keeps_an_existing_sheet(self) -> None:
        # The DemoBuilder suite must not clear or delete a TST_DP_TEMPLATE sheet
        # that was there before the run (#301).
        text = DEMO_TESTS.read_text(encoding="ascii").replace("\r\n", "\n")
        suite = vba_procedure(text, "Private Sub DEMO_TST_Suite_DemoBuilder(")
        guard = suite.index("If TST_DP_SheetExists(HostBook, TEMPLATE_SHEET) Then")
        self.assertLess(guard, suite.index("OwnsSheet = True"))
        self.assertLess(suite.index("OwnsSheet = True"), suite.index("DEMO_Sheet_BuildTemplate TEMPLATE_SHEET,"))
        cleanup = suite[suite.index("SuiteExit:"):]
        self.assertIn("If OwnsSheet Then", cleanup)
        self.assertLess(cleanup.index("If OwnsSheet Then"),
                        cleanup.index("HostBook.Worksheets(TEMPLATE_SHEET).Delete"))
        self.assertEqual(suite.count("HostBook.Worksheets(TEMPLATE_SHEET).Delete"), 1)

    def test_picker_must_be_visible_after_show(self) -> None:
        # Workbook_Open may preload the form hidden, so a loaded form does not
        # prove that DP_Show displayed it (#301). PowerShell's adapter reads a
        # UserForm's Visible as $null, so it is read through IDispatch (#335).
        state = self.code[self.code.index("function Get-PickerState {"):]
        state = state[:state.index("function Set-PackageCheck {")]
        self.assertIn('$getProperty = [System.Reflection.BindingFlags]::GetProperty', state)
        self.assertIn('[System.__ComObject].InvokeMember("Visible", $getProperty, $null, $form, $null)', state)
        self.assertNotIn('$form.Visible', state)
        self.assertIn('if ($visible -isnot [bool]) {', state)
        self.assertIn('return "unreadable"', state)
        self.assertIn('Set-PackageCheck "picker_opens" ($shownState -eq "visible")', self.code)
        self.assertIn('Set-PackageCheck "picker_closes" ($closedState -eq "unloaded")', self.code)
        self.assertNotIn("Test-PickerLoaded", self.code)
        workbook = WORKBOOK_MODULE.read_text(encoding="cp1252")
        self.assertRegex(workbook, r"(?m)^\s+DP_Preload\s*$")

    def test_no_address_joins_cells_with_a_comma(self) -> None:
        # A comma between areas in an address string is read with the locale's
        # list separator when the builder is reached through Application.Run;
        # with a semicolon locale the address fails with error 1004 (#92).
        folders = ("src", "demo", "test")
        pattern = re.compile(r'\.Range\("[A-Z$]+[0-9$]+[^"]*,[^"]*"\)|& "," &')
        for path in sorted(p for folder in folders for p in (ROOT / folder).rglob("*")
                           if p.suffix in (".bas", ".cls", ".frm")):
            for number, line in enumerate(path.read_text(encoding="cp1252").splitlines(), 1):
                if line.lstrip().startswith("'"):
                    continue
                with self.subTest(file=path.name, line=number):
                    self.assertIsNone(pattern.search(line), line.strip())

    def test_ribbon_demo_workbook_gets_the_cover(self) -> None:
        ensure = vba_procedure(self.demo, "Public Function DP_Demo_EnsureDemoSheet(")
        self.assertIn("If ThisWorkbook.IsAddin Then", ensure)
        self.assertIn("DP_Demo_CreateStartSheet Wb\n                M_DemoSheet_FitStartSheet Wb\n", ensure)

    def test_only_empty_default_sheets_are_removed(self) -> None:
        self.assertIn("[int]$excel.WorksheetFunction.CountA($sheet.Cells) -ne 0 -or [int]$sheet.Shapes.Count -ne 0",
                      self.content)
        self.assertIn('throw "The new workbook has a sheet that is not empty: $name"', self.content)

    def test_demo_is_saved_as_a_macro_enabled_workbook(self) -> None:
        self.assertIn("$xlOpenXMLWorkbookMacroEnabled = 52", self.code)
        self.assertIn("$workbook.SaveAs($packagePath, $(if ($Demo -or $Starter) { $xlOpenXMLWorkbookMacroEnabled } "
                      "else { $xlOpenXMLAddIn }))", self.code)
        self.assertIn('$extension = $(if ($Demo -or $Starter) { ".xlsm" } else { ".xlam" })', self.code)

    def test_reopen_enables_macros_for_this_instance_only(self) -> None:
        enable = self.code.index("$excel.AutomationSecurity = $msoAutomationSecurityLow")
        self.assertLess(enable, self.code.index("$addin = $excel.Workbooks.Open($packagePath, 0, $true)"))
        self.assertNotIn("Set-ItemProperty", self.code)

    def test_demo_questions_count_against_the_verdict(self) -> None:
        verdict = self.code[self.code.index("Add-CleanupResult -Summary $summary"):]
        for field in ("opens_on_start", "demo_sheet_works"):
            self.assertIn(f"$summary.ribbon_check.{field} = Read-YesNo", self.code)
            self.assertIn(f"if ($Demo -and -not $summary.ribbon_check.{field})", verdict)
        self.assertIn('if ($Demo -and $summary.demo_content.status -ne "PASS")', verdict)

    def test_insert_items_are_asked_and_count_against_the_verdict(self) -> None:
        # #256: the menu holds Insert Today and Insert Now above Reset and Demo.
        verdict = self.code[self.code.index("Add-CleanupResult -Summary $summary"):]
        self.assertIn("$summary.ribbon_check.insert_writes = Read-YesNo", self.code)
        self.assertIn("'Insert Today' and 'Insert Now', then a separator", self.code)
        self.assertIn("if (-not $summary.ribbon_check.insert_writes)", verdict)
        self.assertIn("Insert Today and Insert Now write: $(Format-Answer $summary.ribbon_check.insert_writes)",
                      self.code)

    def test_nothing_is_read_from_the_console_without_ribbon_check(self) -> None:
        # #257: the questions run only under -RibbonCheck, and the compile
        # fallback fails instead of asking.
        ask = self.code.index("    if ($RibbonCheck) {\n        Write-Host")
        end = self.code.index('        $summary.ribbon_check.status = "ANSWERED"', ask)
        definition = self.code.index("function Read-YesNo {")
        calls = [m.start() for m in re.finditer(r"Read-YesNo ", self.code) if m.start() != definition + 9]
        self.assertEqual(len(calls), 6)
        for call in calls:
            self.assertTrue(ask < call < end, "Read-YesNo outside the -RibbonCheck block")
        self.assertEqual(self.code.count("Read-Host"), 1)
        self.assertIn("[switch]$RibbonCheck", self.code)
        self.assertNotIn("NoRibbonCheck", self.code)
        self.assertIn('status            = $(if ($RibbonCheck) { "NOT_RUN" } else { "NOT_ASKED" })', self.code)
        verdict = self.code[self.code.index("Add-CleanupResult -Summary $summary"):]
        self.assertIn('if ($summary.ribbon_check.status -eq "NOT_ASKED") {', verdict)
        self.assertIn("$summary.package.sha256_after_reopen -ne $summary.package.sha256", verdict)

    def test_compile_fallback_fails_with_its_reason(self) -> None:
        compile_step = self.code[self.code.index("$compileDetail = \"Debug > Compile VBAProject completed"):
                                 self.code.index('$summary.compile = [ordered]@{ status = "PASS"')]
        self.assertIn('$summary.compile = [ordered]@{ status = "FAIL"; detail = $compileDetail }', compile_step)
        self.assertIn("throw (", compile_step)
        self.assertNotIn("Read-YesNo", compile_step)

    def test_package_checks_count_against_the_verdict(self) -> None:
        expected = ["ribbon_callbacks", "macros_run", "picker_opens", "picker_closes"]
        demo = ["opens_on_start", "demo_sheet_shown", "fill_button_macro"]
        self.assertIn("$expectedChecks = @(" + ", ".join(f'"{n}"' for n in expected) + ")", self.code)
        self.assertIn("$expectedChecks += @(" + ", ".join(f'"{n}"' for n in demo) + ")", self.code)
        for name in expected + demo:
            with self.subTest(check=name):
                self.assertRegex(self.code, rf'Set-PackageCheck "{name}" |"{name}"[,)]')
        verdict = self.code[self.code.index("Add-CleanupResult -Summary $summary"):]
        self.assertIn('$summary.reasons += "Package check ${name}: NOT_RUN"', verdict)
        self.assertIn('$summary.package_checks.checks[$name].status -ne "PASS"', verdict)
        self.assertLess(self.code.index("$callbacks = @(Get-RibbonCallbacks -Package $packagePath)"),
                        self.code.index("$addin = $excel.Workbooks.Open($packagePath, 0, $true)"))

    def test_package_checks_name_existing_vba(self) -> None:
        facade = FACADE.read_text(encoding="cp1252")
        shared = SHARED.read_text(encoding="cp1252")
        for name in ("DP_Show", "DP_Close"):
            self.assertRegex(facade, rf"(?m)^Public Sub {name}\(\)")
            self.assertIn(f'$excel.Run($qualifiedPackage + "{name}")', self.code)
        self.assertRegex(shared, r"(?m)^Public Function M_FormBridge_GetLoadedForm\(ByVal UserFormName As String\)")
        self.assertIn('$Excel.Run($Qualified + "M_FormBridge_GetLoadedForm", $script:pickerFormName)', self.code)
        form = re.search(r'Public Const DP_FORM_NAME\s+As String = "([^"]+)"', shared)
        assert form is not None
        self.assertIn(f'$pickerFormName = "{form.group(1)}"', self.code)
        # The last argument of the DEMO_Btn_Add call is the macro the button runs.
        button = re.search(r'DEMO_Btn_Add WS, "(Btn_FillTableColumn)", "Fill Table Column", _\n'
                           r'.*?, _\n\s*"(\w+)"\n', self.demo)
        assert button is not None
        self.assertIn(f'$fillButtonName = "{button.group(1)}"', self.code)
        self.assertRegex(self.demo, rf"(?m)^Public Sub {button.group(2)}\(\)")
        # Excel reports the button's macro in this workbook as [0]!Macro after
        # reopening (seen on the first unattended demo build, #257).
        self.assertIn('$target.Workbook -eq "[0]"', self.code)

    def test_icon_rendering_is_stated_as_not_observed(self) -> None:
        self.assertIn('"Not observed. check-ribbon-resources.py and the injection verifier check the image parts and "',
                      self.code)
        self.assertIn('"Icon rendering:  $($summary.package_checks.icon_rendering)"', self.code)

    def test_launchers_pause_only_with_ribbon_check(self) -> None:
        for launcher in LAUNCHERS:
            with self.subTest(launcher=launcher.name):
                text = launcher.read_text(encoding="ascii")
                self.assertIn('for %%A in (%*) do if /i "%%~A"=="-RibbonCheck" set "PAUSE_AT_END=1"', text)
                guarded = False
                for line in text.splitlines():
                    stripped = line.strip()
                    if stripped == "if defined PAUSE_AT_END (":
                        guarded = True
                    elif stripped == ")" and guarded:
                        guarded = False
                    elif "pause" in stripped.split():
                        self.assertTrue(guarded or stripped.startswith("if defined PAUSE_AT_END "), line)

    def test_summary_names_the_kind(self) -> None:
        self.assertIn('$kind = $(if ($Demo) { "demo" } elseif ($Starter) { "starter" } else { "addin" })', self.code)
        self.assertIn("    kind               = $kind", self.code)

    def test_kinds_match_what_the_assembler_reads(self) -> None:
        self.assertEqual(assemble_release.BUILDER, "tools/Build-Addin.ps1")
        self.assertIn(f'tool               = "{assemble_release.BUILDER}"', self.code)
        self.assertEqual(assemble_release.KINDS, {"xlam": "addin", "xlsm": "demo", "starter": "starter"})
        self.assertIn('$kind = $(if ($Demo) { "demo" } elseif ($Starter) { "starter" } else { "addin" })', self.code)

    def test_package_is_stamped_after_sanitizing_and_before_hashing(self) -> None:
        sanitize = self.code.index('$sanitizer = Join-Path $RepoRoot "tools\\sanitize_package.py"')
        stamp = self.code.index('$stamper = Join-Path $RepoRoot "tools\\stamp_package.py"')
        hashed = self.code.index("$summary.package.sha256 = (Get-FileHash")
        self.assertLess(sanitize, stamp)
        self.assertLess(stamp, hashed)
        self.assertIn('"--commit", $sha, "--version", $version', self.code[stamp:hashed])
        self.assertIn('if ($stamped.Code -ne 0) {', self.code[stamp:hashed])
        self.assertIn('if ($summary.stamp.status -ne "PASS") { $summary.reasons += "Build stamp:', self.code)
        self.assertIn('"Build stamp:     $($summary.stamp.status) - ', self.code)

    def test_launcher_passes_demo(self) -> None:
        launcher = LAUNCHER.read_text(encoding="ascii")
        self.assertIn('-File "%SCRIPT%" -Demo %*', launcher)
        self.assertIn('set "SCRIPT=%~dp0Build-Addin.ps1"', launcher)


if __name__ == "__main__":
    unittest.main()
