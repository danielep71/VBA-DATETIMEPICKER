"""Offline negative fixtures for DateTimePicker-specific adaptations and evidence."""
import copy
import hashlib
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path
from typing import Any

import check
import check_release
import check_source
import check_vba_conditionals as conditionals
import check_vba_jumps as jumps


class DemoBuilderSurfaceTests(unittest.TestCase):
    BUILDER = ("Option Private Module\n"
               "Public Const DEMO_USED As Long = 1\n"
               "Public Const DEMO_UNUSED As Long = 2\n"
               "Public Sub DEMO_Run()\nEnd Sub\n"
               "Private Sub DEMO_Helper()\nEnd Sub\n")

    def test_public_without_outside_consumer_is_reported(self) -> None:
        others = ["Sub A()\n    x = DEMO_USED\n    DEMO_Run\nEnd Sub\n"]
        self.assertEqual(check_source.unconsumed_builder_publics(self.BUILDER, others),
                         ["DEMO_UNUSED"])

    def test_comments_and_member_access_do_not_count_as_consumers(self) -> None:
        others = ["' DEMO_USED DEMO_UNUSED DEMO_Run\nSub A()\n    x = Obj.DEMO_Run\nEnd Sub\n"]
        self.assertEqual(check_source.unconsumed_builder_publics(self.BUILDER, others),
                         ["DEMO_USED", "DEMO_UNUSED", "DEMO_Run"])

    def test_repository_builder_has_no_unconsumed_public(self) -> None:
        self.assertEqual(check_source.run_check(Path(__file__).resolve().parents[1])["findings"],
                         [])

    def test_only_the_document_module_name_may_repeat(self) -> None:
        paths = ["src/addin/ThisWorkbook.cls", "src/modules/M_Same.bas",
                 "src/starter/ThisWorkbook.cls", "test/m_same.bas"]
        self.assertEqual(check_source.duplicate_component_findings(paths),
                         ["test/m_same.bas: duplicate component name"])


class DemoBuilderLayoutTests(unittest.TestCase):
    FAST = "Option Explicit\nOption Private Module\nPublic Sub DEMO_FastMode_Begin()\n" \
           "    Application.ScreenUpdating = False\nEnd Sub\n"
    DEMO = "Option Explicit\nSub DP_Demo_Build()\n    DEMO_FastMode_Begin\nEnd Sub\n"

    def findings(self, extra: dict[str, str]) -> list[str]:
        texts = {"demo/M_DEMO_FASTMODE.bas": self.FAST, "demo/M_DP_DEMO.bas": self.DEMO}
        texts.update(extra)
        return check_source.demo_builder_findings(texts)

    def test_repository_layout_passes(self) -> None:
        self.assertEqual(self.findings({}), [])

    def test_builder_module_must_be_private(self) -> None:
        findings = self.findings({"demo/M_DEMO_FORMAT.bas": "Option Explicit\n"})
        self.assertEqual(findings, ["demo/M_DEMO_FORMAT.bas: a demo builder module must be "
                                    "Option Private Module"])

    def test_settings_change_outside_fast_mode_is_reported(self) -> None:
        text = ("Option Explicit\nOption Private Module\nSub A()\n"
                "    Excel.Application.Calculation = xlCalculationManual\nEnd Sub\n")
        self.assertEqual(self.findings({"demo/M_DEMO_TABLE.bas": text}),
                         ["demo/M_DEMO_TABLE.bas:4: application settings change outside "
                          "demo/M_DEMO_FASTMODE.bas; use DEMO_FastMode_Begin/End"])

    def test_comparisons_comments_and_demo_tests_are_not_settings_changes(self) -> None:
        text = ("Option Explicit\nOption Private Module\nSub A()\n"
                "    ' Application.EnableEvents = False\n"
                "    Ok = (Application.EnableEvents = False)\nEnd Sub\n")
        test = "Option Explicit\nSub T()\n    Application.DisplayAlerts = True\nEnd Sub\n"
        self.assertEqual(self.findings({"demo/M_DEMO_TABLE.bas": text,
                                        "demo/test/M_DEMO_TEST.bas": test}), [])


class LabelHookBindingTests(unittest.TestCase):
    """The label hook, its registry and the form keep one binding contract (#28)."""
    ROOT = Path(__file__).resolve().parent.parent

    def texts(self, **edits: tuple[str, str]) -> dict[str, str]:
        texts = {path: (self.ROOT / path).read_bytes().decode("cp1252")
                 for path in (check_source.LABEL_HOOK, check_source.LABEL_FORM, check_source.LABEL_BRIDGE)}
        names = {"hook": check_source.LABEL_HOOK, "form": check_source.LABEL_FORM,
                 "bridge": check_source.LABEL_BRIDGE}
        for key, (old, new) in edits.items():
            path = names[key.rstrip("0123456789")]
            self.assertIn(old, texts[path])
            texts[path] = texts[path].replace(old, new, 1)
        return texts

    def test_repository_bindings_pass(self) -> None:
        self.assertEqual(check_source.label_hook_binding_findings(self.texts()), [])

    def test_router_action_missing_from_registry_is_reported(self) -> None:
        findings = check_source.label_hook_binding_findings(
            self.texts(bridge=('"CLOSE_PICKER", "CLOSE"', '"CLOSE_PICKER"')))
        self.assertEqual(findings, [f"{check_source.LABEL_BRIDGE}: the router handles CLOSE, "
                                    "which the registry does not list"])

    def test_registry_action_the_router_does_not_handle_is_reported(self) -> None:
        findings = check_source.label_hook_binding_findings(
            self.texts(bridge=('"CLOSE_PICKER", "CLOSE"', '"CLOSE_PICKER", "CLOSE", "UNDO"')))
        self.assertEqual(findings, [f"{check_source.LABEL_BRIDGE}: the registry lists UNDO, "
                                    "which the router does not handle"])

    def test_prefix_mismatch_is_reported(self) -> None:
        findings = check_source.label_hook_binding_findings(
            self.texts(bridge=('= "DAY_PICKED_"', '= "DAY_"')))
        self.assertEqual(findings, [f"{check_source.LABEL_BRIDGE}: DP_LABEL_ACTION_DAY differs "
                                    "from the router's DAY_PICKED_PREFIX"])

    def test_missing_hover_member_is_reported(self) -> None:
        findings = check_source.label_hook_binding_findings(
            self.texts(form=("Public Sub UF_Footer_HoverApply(", "Private Sub UF_Footer_HoverApply(")))
        self.assertEqual(findings, [f"{check_source.LABEL_FORM}: the hover member UF_Footer_HoverApply "
                                    "must be Public Sub (ByVal LabelName As String)"])

    def test_missing_drag_member_is_reported(self) -> None:
        findings = check_source.label_hook_binding_findings(
            self.texts(form=("Public Sub UF_Form_BeginDrag()", "Private Sub UF_Form_BeginDrag()")))
        self.assertEqual(len(findings), 1)
        self.assertIn("the drag member UF_Form_BeginDrag must be a Public Sub", findings[0])

    def test_unregistered_literal_action_is_reported(self) -> None:
        findings = check_source.label_hook_binding_findings(
            self.texts(form=('"SAVE_SETTINGS", "SETTINGS"', '"SAVE_SETINGS", "SETTINGS"')))
        self.assertEqual(len(findings), 1)
        self.assertIn("hook action SAVE_SETINGS is not in the registry", findings[0])

    def test_hook_not_stored_in_a_collection_is_reported(self) -> None:
        findings = check_source.label_hook_binding_findings(
            self.texts(form=("        mFooterLabelHooks.Add LabelHook, TimeLabel.Name\r\n", "")))
        self.assertEqual(len(findings), 1)
        self.assertIn("label hook is not added to a hook collection", findings[0])

    def test_changed_handler_name_is_reported(self) -> None:
        findings = check_source.label_hook_binding_findings(
            self.texts(hook=('ClickHandlerName As String = "UF_PickerPanel_HandleAction"',
                             'ClickHandlerName As String = "UF_HandleAction"')))
        self.assertEqual(findings, [f"{check_source.LABEL_HOOK}: the default ClickHandlerName "
                                    "must be UF_PickerPanel_HandleAction"])


class KeyHookBindingTests(unittest.TestCase):
    """The form declares the member the key hook calls by name (#29)."""
    ROOT = Path(__file__).resolve().parent.parent

    def findings(self, old: str = "", new: str = "") -> list[str]:
        texts = {path: (self.ROOT / path).read_bytes().decode("cp1252")
                 for path in (check_source.KEY_HOOK, check_source.LABEL_FORM)}
        if old:
            self.assertIn(old, texts[check_source.LABEL_FORM])
            texts[check_source.LABEL_FORM] = texts[check_source.LABEL_FORM].replace(old, new, 1)
        return check_source.key_hook_binding_findings(texts)

    def test_repository_binding_passes(self) -> None:
        self.assertEqual(self.findings(), [])

    def test_private_member_is_reported(self) -> None:
        self.assertEqual(
            self.findings("Public Function UF_Form_HandleKey(", "Private Function UF_Form_HandleKey("),
            [f"{check_source.LABEL_FORM}: the key member UF_Form_HandleKey must be a Public Function "
             "As Boolean with 3 parameters"])

    def test_missing_parameter_is_reported(self) -> None:
        self.assertEqual(len(self.findings("    ByVal Shift As Integer, _\r\n    Optional ByVal ControlName",
                                           "    Optional ByVal ControlName")), 1)


class FormResourceTests(unittest.TestCase):
    """check_source rejects each UserForm resource defect it claims to detect (#15)."""
    FORM = "src/forms/UF_X.frm"
    TEXT = 'Begin VB.Form UF_X\r\n   OleObjectBlob   =   "UF_X.frx":0000\r\nEnd\r\n'

    def findings(self, text: str = TEXT, tracked: frozenset[str] = frozenset({"src/forms/UF_X.frx"}),
                 size: int = 100) -> list[str]:
        return check_source.form_resource_findings(self.FORM, text, set(tracked), lambda _: size)

    def test_valid_reference_passes(self) -> None:
        self.assertEqual(self.findings(), [])

    def test_missing_reference_is_reported(self) -> None:
        self.assertEqual(self.findings(text="Begin VB.Form UF_X\r\nEnd\r\n"),
                         [f"{self.FORM}: no form resource reference"])

    def test_untracked_resource_is_reported(self) -> None:
        self.assertEqual(self.findings(tracked=frozenset()),
                         [f"{self.FORM}: missing or unsafe form resource UF_X.frx"])

    def test_resource_outside_the_folder_is_reported(self) -> None:
        text = self.TEXT.replace('"UF_X.frx"', '"..\\UF_X.frx"')
        self.assertEqual(self.findings(text=text),
                         [f"{self.FORM}: missing or unsafe form resource ..\\UF_X.frx"])

    def test_offset_outside_the_resource_is_reported(self) -> None:
        self.assertEqual(self.findings(text=self.TEXT.replace(":0000", ":0064")),
                         [f"{self.FORM}: resource offset is outside UF_X.frx"])

    def test_repository_form_passes(self) -> None:
        root = Path(__file__).resolve().parent.parent
        form = "src/forms/UF_DatePicker.frm"
        text = (root / form).read_bytes().decode("cp1252")
        self.assertEqual(check_source.form_resource_findings(
            form, text, {"src/forms/UF_DatePicker.frx"}, lambda p: (root / p).stat().st_size), [])


class AnalyticsEnvironmentTests(unittest.TestCase):
    """Only the traffic export job may request the analytics environment (#15)."""
    TRAFFIC = ".github/workflows/daily-traffic.yml"

    def findings(self, path: str, text: str) -> list[str]:
        return check_source.workflow_environment_findings({path: text})

    def test_repository_workflows_pass(self) -> None:
        workflows = Path(__file__).resolve().parent.parent / ".github" / "workflows"
        texts = {f".github/workflows/{p.name}": p.read_text(encoding="utf-8") for p in workflows.glob("*.yml")}
        self.assertIn(self.TRAFFIC, texts)
        self.assertEqual(check_source.workflow_environment_findings(texts), [])

    def test_traffic_job_may_request_it(self) -> None:
        self.assertEqual(self.findings(self.TRAFFIC, "jobs:\n  traffic:\n    environment: analytics\n"), [])

    def test_another_job_is_rejected(self) -> None:
        findings = self.findings(".github/workflows/static-checks.yml",
                                 "jobs:\n  checks:\n    environment: analytics  # needed?\n")
        self.assertEqual(len(findings), 1)
        self.assertIn("static-checks.yml:3: job checks requests the analytics environment", findings[0])

    def test_another_job_in_the_traffic_workflow_is_rejected(self) -> None:
        text = "jobs:\n  traffic:\n    environment: analytics\n  report:\n    environment: 'Analytics'\n"
        findings = self.findings(self.TRAFFIC, text)
        self.assertEqual(len(findings), 1)
        self.assertIn("job report requests the analytics environment", findings[0])

    def test_mapping_form_is_rejected(self) -> None:
        text = "jobs:\n  release:\n    environment:\n      url: https://example.invalid\n      name: analytics\n"
        findings = self.findings(".github/workflows/release-check.yml", text)
        self.assertEqual(len(findings), 1)
        self.assertIn("release-check.yml:3: job release requests the analytics environment", findings[0])

    def test_flow_mappings_are_rejected(self) -> None:
        text = ("jobs:\n  build:\n    environment: {name: analytics}\n"
                "  test:\n    environment: {url: 'https://example.org/{name: production}', name: x}\n"
                "  deploy:\n    environment: {name: production}\n")
        findings = self.findings(".github/workflows/x.yml", text)
        self.assertEqual(len(findings), 3, findings)
        for finding, line in zip(findings, ("3", "5", "7"), strict=True):
            self.assertIn(f"x.yml:{line}: job ", finding)
            self.assertIn("declares its environment in a form this check cannot read", finding)

    def test_indented_root_is_rejected(self) -> None:
        text = "  jobs:\n    build:\n      environment: '${{ inputs.target }}'\n"
        findings = self.findings(".github/workflows/x.yml", text)
        self.assertEqual(len(findings), 1, findings)
        self.assertIn("x.yml:1: indents its top-level keys", findings[0])

    def test_quoted_plain_names_pass(self) -> None:
        text = "jobs:\n  deploy:\n    environment: 'github-pages'\n  docs:\n    environment: \"pr.preview_1\"\n"
        self.assertEqual(self.findings(".github/workflows/x.yml", text), [])

    def test_unreadable_forms_are_rejected(self) -> None:
        cases = {"{url: https://example.invalid}": "x.yml:3: job build declares",
                 "*shared": "x.yml:3: uses a YAML anchor, alias or merge key",
                 "&env analytics": "x.yml:3: uses a YAML anchor, alias or merge key",
                 "!!str analytics": "x.yml:3: job build declares",
                 "[analytics]": "x.yml:3: job build declares"}
        for value, expected in cases.items():
            with self.subTest(value=value):
                findings = self.findings(".github/workflows/x.yml", f"jobs:\n  build:\n    environment: {value}\n")
                self.assertEqual(len(findings), 1, findings)
                self.assertIn(expected, findings[0])

    def test_quoted_keys_are_read(self) -> None:
        for text in ('jobs:\n  build:\n    "environment": analytics\n',
                     '"jobs":\n  build:\n    environment: analytics\n',
                     "jobs:\n  build:\n    'environment':\n      'name': analytics\n"):
            with self.subTest(text=text):
                findings = self.findings(".github/workflows/x.yml", text)
                self.assertTrue(any("job build requests the analytics environment" in f for f in findings),
                                findings)

    def test_quoted_traffic_job_is_accepted(self) -> None:
        self.assertEqual(self.findings(self.TRAFFIC, '"jobs":\n  "traffic":\n    "environment": analytics\n'), [])

    def test_other_spellings_fail_closed(self) -> None:
        for text in ("jobs:\n  build: {runs-on: x, environment: analytics}\n",
                     "x: &env analytics\njobs:\n  build:\n    environment: *env\n",
                     'jobs:\n  build:\n    environment: "analyt\\x69cs"\n',
                     "env:\n  TARGET: Analytics\n"):
            with self.subTest(text=text):
                findings = self.findings(".github/workflows/x.yml", text)
                self.assertTrue(findings, text)

    def test_uninspectable_job_shapes_fail_closed(self) -> None:
        cases = {
            "jobs:\n  build: {runs-on: x, environment: '${{ inputs.target }}', steps: []}\n":
                "x.yml:2: job build is declared in a form this check cannot inspect",
            "jobs:\n  build: {runs-on: x, environment: production}\n":
                "x.yml:2: job build is declared in a form this check cannot inspect",
            "jobs: {build: {environment: '${{ inputs.target }}'}}\n":
                "x.yml:1: declares jobs inline",
            "x: &d\n  environment: '${{ inputs.t }}'\njobs:\n  build:\n    <<: *d\n":
                "x.yml:5: uses a YAML anchor, alias or merge key inside jobs",
            "jobs:\n  build: &b\n    runs-on: x\n":
                "x.yml:2: uses a YAML anchor, alias or merge key inside jobs",
        }
        for text, expected in cases.items():
            with self.subTest(text=text):
                findings = self.findings(".github/workflows/x.yml", text)
                self.assertEqual(len(findings), 1, findings)
                self.assertIn(expected, findings[0])

    def test_shell_operators_are_not_yaml_references(self) -> None:
        text = ("jobs:\n  build:\n    steps:\n      - run: |\n          a && b\n"
                "          ls *.yml &>/dev/null\n          case x in\n          *.py) echo ;;\n"
                "          &x\n          esac\n      - run: >-\n          *.md\n    runs-on: x\n")
        self.assertEqual(self.findings(".github/workflows/x.yml", text), [])

    def test_escaped_keys_and_values_are_decoded(self) -> None:
        cases = {
            'jobs:\n  build:\n    environment: "$\\x7b{ inputs.target }}"\n':
                "x.yml:3: job build computes its environment from an expression",
            "jobs:\n  build:\n    \"environm\\u0065nt\": '${{ inputs.target }}'\n":
                "x.yml:3: job build computes its environment from an expression",
            'jobs:\n  build:\n    environment: "\\x61nalytics"\n':
                "x.yml:3: job build requests the analytics environment",
        }
        for text, expected in cases.items():
            with self.subTest(text=text):
                findings = self.findings(".github/workflows/x.yml", text)
                self.assertEqual(len(findings), 1, findings)
                self.assertIn(expected, findings[0])

    def test_space_before_key_separator_is_read(self) -> None:
        for text in ("jobs :\n  build:\n    environment: ${{ inputs.target }}\n",
                     '"jobs" :\n  build:\n    environment : ${{ inputs.target }}\n',
                     "jobs:\n  build :\n    'environment'  :  ${{ inputs.target }}\n"):
            with self.subTest(text=text):
                findings = self.findings(".github/workflows/x.yml", text)
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("x.yml:3: job build computes its environment from an expression", findings[0])

    def test_multiline_environment_scalars_fail_closed(self) -> None:
        cases = {
            'jobs:\n  build:\n    environment: "$\\\n      {{ inputs.target }}"\n    runs-on: x\n':
                "x.yml:3: job build declares its environment in a form this check cannot read",
            "jobs:\n  build:\n    environment: prod\n      uction\n":
                "x.yml:4: job build continues its environment on a line this check cannot read",
            "jobs:\n  build:\n    environment:\n      name: prod\n        uction\n":
                "x.yml:5: job build continues its environment on a line this check cannot read",
        }
        for text, expected in cases.items():
            with self.subTest(text=text):
                findings = self.findings(".github/workflows/x.yml", text)
                self.assertEqual(len(findings), 1, findings)
                self.assertIn(expected, findings[0])

    def test_quoted_scripts_are_not_yaml_references(self) -> None:
        text = ("jobs:\n  build:\n    steps:\n      - run: 'echo \"Files: *.py\"'\n"
                "      - run: \"ls : *.md && echo \\\"&x\\\"\"\n    environment: production\n"
                "    runs-on: x\n")
        self.assertEqual(self.findings(".github/workflows/x.yml", text), [])

    def test_explicit_keys_fail_closed(self) -> None:
        cases = {
            "jobs:\n  build:\n    ? environment\n    : '${{ inputs.target }}'\n": "x.yml:3:",
            "jobs:\n  build:\n    runs-on: x\n    ? environment\n    : production\n": "x.yml:4:",
            "jobs:\n  ? build\n  : {environment: analytics}\n": "x.yml:2:",
            "? jobs\n: {}\n": "x.yml:1:",
        }
        for text, expected in cases.items():
            with self.subTest(text=text):
                findings = self.findings(".github/workflows/x.yml", text)
                self.assertTrue(findings, text)
                self.assertIn(expected, findings[0])
                self.assertIn("uses a key form this check cannot inspect", findings[0])

    def test_sequences_at_key_indent_pass(self) -> None:
        text = ("---\non:\n- push\njobs:\n  build:\n    steps:\n    - uses: actions/checkout\n"
                "    -   run: echo ok\n    environment: production\n")
        self.assertEqual(self.findings(".github/workflows/x.yml", text), [])

    def test_unresolved_environment_values_fail_closed(self) -> None:
        cases = {
            "jobs:\n  build:\n    environment:\n      '${{ inputs.target }}'\n":
                "x.yml:4: job build continues its environment on a line this check cannot read",
            "jobs:\n  build:\n    environment:\n      name:\n        '${{ inputs.target }}'\n":
                "x.yml:4: job build continues its environment on a line this check cannot read",
            "jobs:\n  build:\n    environment:\n      url: https://example.invalid\n    runs-on: x\n":
                "x.yml:3: job build declares an environment mapping without a name",
            "jobs:\n  build:\n    environment:\n  test:\n    runs-on: x\n":
                "x.yml:3: job build declares an environment mapping without a name",
            "jobs:\n  build:\n    environment:\n":
                "x.yml:3: job build declares an environment mapping without a name",
        }
        for text, expected in cases.items():
            with self.subTest(text=text):
                findings = self.findings(".github/workflows/x.yml", text)
                self.assertEqual(len(findings), 1, findings)
                self.assertIn(expected, findings[0])

    def test_environment_mapping_with_other_keys_passes(self) -> None:
        text = ("jobs:\n  build:\n    environment:\n      url: ${{ steps.x.outputs.url }}\n"
                "      name: production\n    runs-on: x\n")
        self.assertEqual(self.findings(".github/workflows/x.yml", text), [])

    def test_expression_is_rejected(self) -> None:
        findings = self.findings(".github/workflows/x.yml",
                                 "jobs:\n  build:\n    environment: ${{ inputs.target }}\n")
        self.assertEqual(len(findings), 1)
        self.assertIn("computes its environment from an expression", findings[0])

    def test_other_environments_comments_and_env_keys_pass(self) -> None:
        text = ("# environment: analytics\njobs:\n  deploy:\n    # environment: analytics\n"
                "    environment: production  # not analytics\n    env:\n      environment: staging\n")
        self.assertEqual(self.findings(".github/workflows/x.yml", text), [])

    def test_env_key_named_environment_is_not_a_job_environment(self) -> None:
        text = "jobs:\n  deploy:\n    env:\n      environment: analytics\n"
        findings = self.findings(".github/workflows/x.yml", text)
        self.assertEqual(len(findings), 1, findings)
        self.assertIn("x.yml:4: names analytics outside", findings[0])

    def test_four_space_indentation_is_read(self) -> None:
        findings = self.findings(".github/workflows/x.yml",
                                 "jobs:\n    build:\n        steps: []\n        environment: analytics\n")
        self.assertEqual(len(findings), 1)
        self.assertIn("x.yml:4: job build requests the analytics environment", findings[0])


class WorkflowFailurePolicyTests(unittest.TestCase):
    """No workflow step may silently discard a failure (#15)."""

    def findings(self, text: str) -> list[str]:
        return check_source.workflow_failure_findings({".github/workflows/x.yml": text})

    def step(self, body: str, job: str = "") -> str:
        return "jobs:\n  build:\n    runs-on: ubuntu-24.04\n" + job + "    steps:\n" + body

    def test_repository_workflows_pass(self) -> None:
        workflows = Path(__file__).resolve().parent.parent / ".github" / "workflows"
        texts = {f".github/workflows/{p.name}": p.read_text(encoding="utf-8") for p in workflows.glob("*.yml")}
        self.assertGreater(len(texts), 5)
        self.assertEqual(check_source.workflow_failure_findings(texts), [])

    def test_job_continue_on_error_is_rejected(self) -> None:
        findings = self.findings(self.step("      - run: make\n", job="    continue-on-error: true\n"))
        self.assertEqual(len(findings), 1)
        self.assertIn("x.yml:4: job build sets continue-on-error", findings[0])
        self.assertEqual(self.findings(self.step("      - run: make\n", job="    continue-on-error: false\n")), [])

    def test_step_continue_on_error_needs_advisory_name_or_enforcement(self) -> None:
        cases = {
            "      - name: Lint\n        continue-on-error: true\n        run: make\n": 1,
            "      - name: Lint\n        continue-on-error: ${{ matrix.experimental }}\n        run: make\n": 1,
            "      - name: Lint (advisory)\n        continue-on-error: true\n        run: make\n": 0,
            "      - id: lint\n        continue-on-error: true\n        run: make\n"
            "      - run: test \"$OUT\" = success\n        env:\n          OUT: ${{ steps.lint.outcome }}\n": 0,
            "      - id: lint\n        continue-on-error: true\n        run: make\n"
            "      - run: test \"$OUT\" = success\n        env:\n          OUT: ${{ steps.lint.conclusion }}\n": 1,
            "      - run: test \"$OUT\" = success\n        env:\n          OUT: ${{ steps.lint.outcome }}\n"
            "      - id: lint\n        continue-on-error: true\n        run: make\n": 1,
            "      - id: lint\n        continue-on-error: true\n        uses: actions/upload-artifact@0\n": 1,
        }
        for body, expected in cases.items():
            with self.subTest(body=body):
                findings = self.findings(self.step(body))
                self.assertEqual(len(findings), expected, findings)
                if expected:
                    self.assertIn("sets continue-on-error", findings[0])

    def test_swallowed_exit_codes_are_rejected(self) -> None:
        cases = {
            "make || true": "discards a failure with || true",
            "make || :": "discards a failure with || :",
            "make || exit 0": "turns a failure into success with exit 0",
            "make || echo failed": "replaces a failure with echo and no exit",
            "make || { echo failed; }": "replaces a failure with echo and no exit",
            "make || rc=$?": "captures the exit status in rc but never reads it",
            "set +e": "turns off errexit or pipefail",
            "set +o pipefail": "turns off errexit or pipefail",
            "set -u +e": "turns off errexit or pipefail",
            "make \\\n  || true": "discards a failure with || true",
            "make ||\ntrue": "discards a failure with || true",
            "make ||\n\n  :": "discards a failure with || :",
            "make &&\n  make install || true": "discards a failure with || true",
            "make | cat || true": "discards a failure with || true",
            "make && cat log || true": "discards a failure with || true",
            "echo \" # message\"; make || true": "discards a failure with || true",
            "echo ' # message'; make || true": "discards a failure with || true",
            "make || {\n  echo failed\n}": "replaces a failure with echo and no exit",
            "make || (echo failed)": "replaces a failure with echo and no exit",
            "make || (\n  echo failed\n)": "replaces a failure with echo and no exit",
            "make || echo \"exit\"": "replaces a failure with echo and no exit",
            "make || { echo \"return 1\"; }": "replaces a failure with echo and no exit",
            "version=\"$(make || true)\"": "discards a failure with || true",
            "echo \"`make || true`\"": "discards a failure with || true",
        }
        for script, reason in cases.items():
            with self.subTest(script=script):
                body = "      - name: Build\n        shell: bash\n        run: |\n" + "".join(
                    f"          {line}\n" for line in script.splitlines())
                findings = self.findings(self.step(body))
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("step build/Build " + reason, findings[0])

    def test_failing_fallbacks_and_diagnostics_pass(self) -> None:
        for script in ("make || exit 1", "make || { echo failed; exit 1; }", "make || exit \"$status\"",
                       "status=0\nmake || status=$?\nexit \"$status\"", "head -c 2000 out.txt || true",
                       "[ \"$a\" -lt 2 ] || [ \"$a\" -ge 3 ]", "make || make retry", "set -euo pipefail",
                       "set +x", "echo '|| true'", "echo done  # || true",
                       "echo ${{ inputs.mode || 'full' }}", "cat a.log | head -5 || true",
                       "make || {\n  echo failed\n  exit 1\n}", "make || (echo failed; exit 1)",
                       "echo \"${#items[@]} # not a comment\" || exit 1",
                       "echo \"Do not use set +e\"", "echo \"failed || echo warning\"",
                       "echo \"say \\\"|| true\\\" here\""):
            with self.subTest(script=script):
                body = "      - name: Build\n        shell: bash\n        run: |\n" + "".join(
                    f"          {line}\n" for line in script.splitlines())
                self.assertEqual(self.findings(self.step(body)), [])

    def test_pipes_need_bash_or_pipefail(self) -> None:
        body = "      - run: make | tee build.log\n"
        findings = self.findings(self.step(body))
        self.assertEqual(len(findings), 1)
        self.assertIn("pipes commands without pipefail", findings[0])
        self.assertEqual(self.findings(self.step("      - shell: sh\n        run: |\n"
                                                 "          set -o pipefail\n          make | tee log\n")), [])
        self.assertEqual(self.findings(self.step("      - shell: bash\n        run: make | tee log\n")), [])
        self.assertEqual(self.findings(self.step(body, job="    defaults:\n      run:\n        shell: bash\n")), [])
        self.assertEqual(self.findings("defaults:\n  run:\n    shell: bash\n" + self.step(body)), [])
        self.assertEqual(len(self.findings(self.step("      - shell: sh\n        run: make | tee log\n"))), 1)
        for script in ("echo 'Enable set -o pipefail'\nmake | tee log",
                       "echo \"Enable set -o pipefail\"\nmake | tee log",
                       "echo set -o pipefail\nmake | tee log",
                       "make |\n  tee log", "make | tee log\nset -o pipefail",
                       "make | tee log; set -o pipefail",
                       "if true; then set -o pipefail; fi\nmake | tee log",
                       "(set -o pipefail)\nmake | tee log", "true && set -o pipefail\nmake | tee log",
                       "set -o pipefail | cat\nmake | tee log", "echo \"$(make | tee log)\""):
            with self.subTest(script=script):
                body = "      - run: |\n" + "".join(f"          {line}\n" for line in script.splitlines())
                findings = self.findings(self.step(body))
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("pipes commands without pipefail", findings[0])
        for script in ("set -e -o pipefail\nmake | tee log", "set -o pipefail; make | tee log",
                       "echo \"a | b\"\nset -o pipefail\nmake | tee log"):
            with self.subTest(script=script):
                body = "      - run: |\n" + "".join(f"          {line}\n" for line in script.splitlines())
                self.assertEqual(self.findings(self.step(body)), [])

    def test_uninspectable_shells_fail_closed(self) -> None:
        findings = self.findings(self.step("      - shell: pwsh\n        run: make\n"))
        self.assertIn("uses shell pwsh", findings[0])
        findings = self.findings(self.step("      - shell: bash {0}\n        run: make\n"))
        self.assertIn("uses shell bash {0}", findings[0])
        windows = "jobs:\n  build:\n    runs-on: windows-latest\n    steps:\n      - run: make\n"
        self.assertIn("runs on Windows with the default shell", self.findings(windows)[0])

    def test_unreadable_forms_fail_closed(self) -> None:
        findings = self.findings(self.step("      - {name: Build, run: make || true}\n"))
        self.assertEqual(len(findings), 1)
        self.assertIn("job build has a step this check cannot read", findings[0])
        for steps in ("    steps: [{run: \"make || true\"}]\n", "    steps: make\n"):
            with self.subTest(steps=steps):
                findings = self.findings("jobs:\n  build:\n    runs-on: ubuntu-24.04\n" + steps)
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("x.yml:4: job build declares its steps in a form this check cannot read",
                              findings[0])
        findings = self.findings(self.step("      - name: Build\n        ? run\n        : make || true\n"))
        self.assertIn("uses a form the failure-policy check cannot read", findings[0])

    def test_quoted_inline_scripts_are_read(self) -> None:
        for body in ("      - run: \"make || true\"\n", "      - run: 'make || true'\n",
                     "      - run: make\n          || true\n"):
            with self.subTest(body=body):
                findings = self.findings(self.step(body))
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("discards a failure with || true", findings[0])

    def test_quoted_keys_and_same_indent_sequences_are_read(self) -> None:
        text = ("jobs:\n  build:\n    runs-on: ubuntu-24.04\n    steps:\n    - name: Build\n"
                "      \"continue-on-error\": true\n      run: make\n")
        findings = self.findings(text)
        self.assertEqual(len(findings), 1)
        self.assertIn("x.yml:6: step build/Build sets continue-on-error", findings[0])


class ScheduledHealthTests(unittest.TestCase):
    """Every scheduled workflow is followed by an independent health check (#15)."""

    HEALTH = ".github/workflows/workflow-health.yml"

    def scheduled(self, name: str, cron: str = "17 5 * * *") -> str:
        return f"name: {name}\non:\n  schedule:\n    - cron: \"{cron}\"\njobs: {{}}\n"

    def health(self, names: list[str], types: str = "completed", branch: str = "main") -> str:
        listed = "".join(f"      - {name}\n" for name in names)
        return ("name: Health\non:\n  schedule:\n    - cron: \"41 7 * * *\"\n  workflow_run:\n"
                f"    workflows:\n{listed}    types:\n      - {types}\n    branches:\n      - {branch}\n")

    def findings(self, workflows: dict[str, str]) -> list[str]:
        return check_source.scheduled_health_findings(workflows)

    def test_repository_workflows_pass(self) -> None:
        workflows = Path(__file__).resolve().parent.parent / ".github" / "workflows"
        texts = {f".github/workflows/{p.name}": p.read_text(encoding="utf-8") for p in workflows.glob("*.yml")}
        self.assertIn(self.HEALTH, texts)
        self.assertEqual(self.findings(texts), [])
        scheduled, _ = check_source.scheduled_workflows(texts)
        self.assertEqual(scheduled[".github/workflows/daily-traffic.yml"], ("Daily traffic export", 24))
        self.assertEqual(scheduled[".github/workflows/codeql.yml"][1], 168)

    def test_cron_cadence(self) -> None:
        cases = {"17 5 * * *": 24, "0 0 * * *": 24, "23 5 * * 1": 168, "0 6 * * 7": 168,
                 "*/5 * * * *": None, "0 */6 * * *": None, "0 6 1 * *": None, "0 6 * 1 *": None,
                 "0 6 * * 1-5": None, "0 6 * * 8": None, "60 6 * * *": None, "0 24 * * *": None,
                 "0 6 * *": None, "": None}
        for cron, cadence in cases.items():
            with self.subTest(cron=cron):
                self.assertEqual(check_source.cron_cadence_hours(cron), cadence)
        self.assertEqual(check_source.freshness_hours(24), 54)
        self.assertEqual(check_source.freshness_hours(168), 342)

    def test_no_scheduled_workflow_needs_no_health_check(self) -> None:
        self.assertEqual(self.findings({".github/workflows/x.yml": "name: X\non:\n  push:\njobs: {}\n"}), [])

    def test_scheduled_workflow_without_health_check_is_rejected(self) -> None:
        findings = self.findings({".github/workflows/x.yml": self.scheduled("X")})
        self.assertEqual(len(findings), 1)
        self.assertIn("workflow-health.yml: missing or not scheduled", findings[0])

    def test_health_check_must_follow_every_other_scheduled_workflow(self) -> None:
        base = {".github/workflows/a.yml": self.scheduled("Alpha"),
                ".github/workflows/b.yml": self.scheduled("Beta", "23 5 * * 1")}
        self.assertEqual(self.findings({**base, self.HEALTH: self.health(["Alpha", "Beta"])}), [])
        missing = self.findings({**base, self.HEALTH: self.health(["Alpha"])})
        self.assertEqual(len(missing), 1)
        self.assertIn("does not list scheduled workflow 'Beta'", missing[0])
        extra = self.findings({**base, self.HEALTH: self.health(["Alpha", "Beta", "Gamma"])})
        self.assertEqual(len(extra), 1)
        self.assertIn("lists 'Gamma', which is not another scheduled workflow", extra[0])
        unscheduled = self.findings({".github/workflows/a.yml": "name: Alpha\non:\n  push:\njobs: {}\n",
                                     self.HEALTH: self.health(["Alpha"])})
        self.assertEqual(len(unscheduled), 1)

    def test_health_trigger_types_and_branches_are_fixed(self) -> None:
        base = {".github/workflows/a.yml": self.scheduled("Alpha")}
        types = self.findings({**base, self.HEALTH: self.health(["Alpha"], types="requested")})
        self.assertEqual(len(types), 1)
        self.assertIn("types must be exactly [completed]", types[0])
        branches = self.findings({**base, self.HEALTH: self.health(["Alpha"], branch="release/**")})
        self.assertEqual(len(branches), 1)
        self.assertIn("branches must be exactly [main]", branches[0])

    def test_unreadable_schedule_or_missing_name_is_rejected(self) -> None:
        cases = {
            self.scheduled("X", "0 */6 * * *"): "must be one daily or weekly cron",
            "name: X\non:\n  schedule:\n    - cron: \"1 1 * * *\"\n    - cron: \"2 2 * * *\"\njobs: {}\n":
                "must be one daily or weekly cron",
            "on:\n  schedule:\n    - cron: \"1 1 * * *\"\njobs: {}\n": "needs a name",
        }
        for text, message in cases.items():
            with self.subTest(text=text):
                findings = self.findings({".github/workflows/x.yml": text,
                                          self.HEALTH: self.health([])})
                self.assertTrue(any(message in finding for finding in findings), findings)
        unreadable = self.findings({".github/workflows/x.yml": self.scheduled("X", "0 */6 * * *"),
                                    self.HEALTH: self.health(["X"])})
        self.assertEqual(len(unreadable), 1, unreadable)

    def test_duplicate_scheduled_names_are_rejected(self) -> None:
        findings = self.findings({".github/workflows/a.yml": self.scheduled("Alpha"),
                                  ".github/workflows/b.yml": self.scheduled("Alpha"),
                                  self.HEALTH: self.health(["Alpha"])})
        self.assertEqual(len(findings), 1)
        self.assertIn("is also used by .github/workflows/a.yml", findings[0])


class SecretOutputTests(unittest.TestCase):
    """Secret material is never written to diagnostic output (#15)."""

    def findings(self, steps: str, env: str = "") -> list[str]:
        text = "jobs:\n  build:\n    runs-on: ubuntu-24.04\n" + env + "    steps:\n" + steps
        return check_source.secret_output_findings({".github/workflows/x.yml": text})

    def step(self, script: str, env: str = "          TOKEN: ${{ secrets.API_TOKEN }}\n") -> str:
        body = "".join(f"          {line}\n" for line in script.splitlines())
        return "      - name: Use\n        shell: bash\n        env:\n" + env + "        run: |\n" + body

    def test_repository_workflows_pass(self) -> None:
        workflows = Path(__file__).resolve().parent.parent / ".github" / "workflows"
        texts = {f".github/workflows/{p.name}": p.read_text(encoding="utf-8") for p in workflows.glob("*.yml")}
        self.assertEqual(check_source.secret_output_findings(texts), [])

    def test_expression_inside_a_script_is_rejected(self) -> None:
        for expression in ("${{ secrets.API_TOKEN }}", "${{ github.token }}", "${{ steps.app.outputs.token }}"):
            with self.subTest(expression=expression):
                findings = self.findings(f"      - run: curl -H \"Authorization: Bearer {expression}\" x\n")
                self.assertEqual(len(findings), 1)
                self.assertIn("pass it through env", findings[0])
        self.assertEqual(self.findings("      - run: echo ${{ github.sha }}\n"), [])

    def test_tracing_is_rejected(self) -> None:
        for script in ("set -x", "set -euxo pipefail", "set -o xtrace", "bash -x build.sh", "set -e -x",
                       "bash -e -x build.sh", "set -o pipefail -o xtrace", "bash --norc -eo pipefail -x b.sh"):
            with self.subTest(script=script):
                findings = self.findings(self.step(script, env="          A: b\n"))
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("tracing", findings[0])
        for script in ("set -euo pipefail\nset +x", "set +o xtrace", "bash -e build.sh", "ssh -x host"):
            with self.subTest(script=script):
                self.assertEqual(self.findings(self.step(script, env="          A: b\n")), [])
        shell = self.findings("      - run: make\n        shell: bash -x {0}\n")
        self.assertEqual(len(shell), 1)
        self.assertIn("runs its shell with tracing", shell[0])
        substitution = self.findings(self.step('echo "$(set -x; make)"', env="          A: b\n"))
        self.assertEqual(len(substitution), 1, substitution)
        for script in ('echo "Do not enable set -x"', "echo 'run bash -x to debug'"):
            with self.subTest(script=script):
                self.assertEqual(self.findings(self.step(script, env="          A: b\n")), [])

    def test_tracing_pattern_is_linear(self) -> None:
        # "+o -A" repeated used to have two readings per repetition, so a
        # failing search took exponential time (CodeQL py/redos).
        self.assertIsNone(check_source.XTRACE.search("set " + "+o -A " * 40 + "!"))
        self.assertIsNotNone(check_source.XTRACE.search("set +o errexit -o pipefail -x"))

    def test_tracing_in_inherited_defaults_is_rejected(self) -> None:
        defaults = "defaults:\n  run:\n    shell: bash -x {0}\n"
        text = defaults + "jobs:\n  build:\n    runs-on: ubuntu-24.04\n    steps:\n      - run: make\n"
        findings = check_source.secret_output_findings({".github/workflows/x.yml": text})
        self.assertEqual(findings, [".github/workflows/x.yml:3: defaults.run.shell runs every step's shell "
                                    "with tracing; a trace prints every expanded value"])
        job_defaults = "    defaults:\n      run:\n        shell: bash -e -o xtrace {0}\n"
        job = self.findings("      - run: make\n", env=job_defaults)
        self.assertEqual(len(job), 1, job)
        self.assertIn("job build defaults.run.shell", job[0])
        plain = self.findings("      - run: make\n", env="    defaults:\n      run:\n        shell: bash -e {0}\n")
        self.assertEqual(plain, [])

    def test_debug_logging_is_rejected(self) -> None:
        for key in ("ACTIONS_STEP_DEBUG", "ACTIONS_RUNNER_DEBUG"):
            with self.subTest(key=key):
                findings = self.findings("      - run: make\n", env=f"    env:\n      {key}: true\n")
                self.assertEqual(len(findings), 1)
                self.assertIn("debug logging", findings[0])

    def test_printing_a_credential_is_rejected(self) -> None:
        for script in ('echo "$TOKEN"', "printf '%s\\n' \"${TOKEN}\"", 'if true; then echo $TOKEN; fi',
                       'echo "token=$TOKEN" && make', 'echo "$TOKEN" >&2', 'echo "$TOKEN" 1>&2',
                       "printf '%s\\n' \"${TOKEN:0:8}\" > /dev/stderr", 'echo "$TOKEN" 2>/dev/null',
                       'echo "a > b $TOKEN"', '(echo "${TOKEN:0:8}")', 'x=$(date); (echo "$TOKEN")'):
            with self.subTest(script=script):
                findings = self.findings(self.step(script))
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("prints TOKEN to the log", findings[0])
        allowed = ('echo "::add-mask::$TOKEN"', 'printf %s "$TOKEN" | gh auth login --with-token',
                   'value=$(printf %s "$TOKEN")', 'value="$( (echo "$TOKEN") )"', 'value=`echo $TOKEN`',
                   'echo "$TOKEN" > token.txt', "echo '$TOKEN'",
                   'echo "$TOKEN">>"$RUNNER_TEMP/t"', 'echo "$TOKEN" &> out.log',
                   'echo "$TOKENS_DIR"', 'curl -H "Authorization: Bearer $TOKEN" https://api.github.com')
        for script in allowed:
            with self.subTest(script=script):
                self.assertEqual(self.findings(self.step(script)), [])

    def test_credentials_come_from_any_env_level(self) -> None:
        job_env = "    env:\n      TOKEN: ${{ github.token }}\n"
        findings = self.findings("      - shell: bash\n        run: echo \"$TOKEN\"\n", env=job_env)
        self.assertEqual(len(findings), 1)
        plain = self.findings(self.step('echo "$TOKEN"', env="          TOKEN: not-a-secret\n"))
        self.assertEqual(plain, [])
        overridden = self.findings(self.step('echo "$TOKEN"', env="          TOKEN: public-status\n"),
                                   env=job_env)
        self.assertEqual(overridden, [])
        promoted = self.findings(self.step('echo "$TOKEN"'), env="    env:\n      TOKEN: public-status\n")
        self.assertEqual(len(promoted), 1, promoted)

    def test_environment_dump_is_rejected_when_a_credential_is_present(self) -> None:
        for script in ("env", "printenv", "export -p", "set", "make; env | sort"):
            with self.subTest(script=script):
                findings = self.findings(self.step(script))
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("dumps its environment, which holds TOKEN", findings[0])
        for script in ("env FOO=1 make", "set -euo pipefail", "printenv HOME"):
            with self.subTest(script=script):
                self.assertEqual(self.findings(self.step(script)), [])
        self.assertEqual(self.findings(self.step("env", env="          A: b\n")), [])

    def test_base64_of_a_credential_needs_a_mask(self) -> None:
        derive = "basic=$(printf 'x-access-token:%s' \"$TOKEN\" | base64 -w0)\nauth=\"basic $basic\""
        findings = self.findings(self.step(derive))
        self.assertEqual(len(findings), 1)
        self.assertIn("derives a value from TOKEN with base64", findings[0])
        masked = derive.replace("\nauth", "\necho \"::add-mask::$basic\"\nauth")
        self.assertEqual(self.findings(self.step(masked)), [])
        unmasked = ('echo "::add-mask::$TOKEN"\nprintf %s "$TOKEN" | base64',
                    derive + '\necho "::add-mask::$basic"',
                    derive.replace("\nauth", '\necho "::add-mask::$other"\nauth'),
                    'echo "$(printf %s "$TOKEN" | base64)"\necho "::add-mask::x"',
                    "basic=$(printf %s \"$TOKEN\" | base64); echo \"$basic\"\necho \"::add-mask::$basic\"",
                    derive.replace("\nauth", '\necho "::add-mask::$basic" > mask.txt\nauth'))
        for script in unmasked:
            with self.subTest(script=script):
                findings = self.findings(self.step(script))
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("make ::add-mask:: its first use", findings[0])


class HarnessLayoutTests(unittest.TestCase):
    """The split harness keeps one runner, private suites and a complete registry (#61)."""
    RUNNER = ("Option Explicit\n"
              "Public Sub TST_DP_RunAll()\nEnd Sub\n"
              "Public Sub TST_DP_RunSuites(ByVal SuiteNames As String)\nEnd Sub\n")
    SUPPORT = ("Option Explicit\nOption Private Module\n"
               "Private Function TST_DP_SuiteRegistry() As Collection\n"
               '        TST_DP_RegisterSuite Registry, "Environment", TST_DP_SUITE_CORE\n'
               '        TST_DP_RegisterSuite Registry, "UISmoke", TST_DP_SUITE_UISMOKE\n'
               "End Function\n"
               "Private Sub TST_DP_RunSuiteSafe(ByVal SuiteName As String)\n"
               "        Select Case VBA.UCase$(SuiteName)\n"
               '            Case "ENVIRONMENT"\n'
               '            Case "UISMOKE"\n'
               "        End Select\n"
               "End Sub\n")

    def texts(self, **changes: str) -> dict[str, str]:
        texts = {"test/M_cDP_Test.bas": self.RUNNER, "test/M_cDP_TestSupport.bas": self.SUPPORT}
        texts.update({key.replace("__", "/").replace("_bas", ".bas"): value for key, value in changes.items()})
        return texts

    def test_consistent_layout_passes(self) -> None:
        self.assertEqual(check_source.harness_layout_findings(self.texts()), [])

    def test_suite_module_must_be_option_private(self) -> None:
        findings = check_source.harness_layout_findings(
            self.texts(test__M_cDP_TestUI_bas="Option Explicit\nPublic Sub TST_DP_RunSuite_UISmoke()\nEnd Sub\n"))
        self.assertTrue(any("must be Option Private Module" in f for f in findings), findings)
        self.assertTrue(any("TST_DP_RunSuite_UISmoke would be listed by Alt+F8" in f for f in findings), findings)

    def test_unintended_runner_macro_is_reported(self) -> None:
        runner = self.RUNNER + "Public Sub TST_DP_Debug()\nEnd Sub\n"
        findings = check_source.harness_layout_findings(self.texts(test__M_cDP_Test_bas=runner))
        self.assertEqual(len(findings), 1)
        self.assertIn("TST_DP_Debug would be listed by Alt+F8", findings[0])

    def test_registry_and_dispatch_must_agree(self) -> None:
        support = self.SUPPORT.replace('            Case "UISMOKE"\n', '            Case "TIMER"\n')
        findings = check_source.harness_layout_findings(self.texts(test__M_cDP_TestSupport_bas=support))
        self.assertEqual(sorted(findings), [
            "test/M_cDP_TestSupport.bas: TST_DP_RunSuiteSafe case TIMER is not registered",
            "test/M_cDP_TestSupport.bas: registered suite UISmoke has no TST_DP_RunSuiteSafe case"])


class DemoBoundaryTests(unittest.TestCase):
    DEMO = {"demo/M_DP_DEMO.bas": ("Option Explicit\n"
                                   "Public Function DP_Demo_Ensure() As Object\nEnd Function\n"
                                   "Public Const DEMO_COLOR As Long = 1\n"
                                   "Private Sub DP_Demo_Helper()\nEnd Sub\n")}

    def test_direct_reference_to_demo_is_reported(self) -> None:
        production = {"src/modules/M_Core.bas": "Sub A()\n    Set S = DP_Demo_Ensure()\n"
                                                "    C = M_DP_DEMO.DEMO_COLOR\nEnd Sub\n"}
        findings = check_source.demo_references_in_production(production, self.DEMO)
        self.assertEqual(len(findings), 2)
        self.assertTrue(any("DP_Demo_Ensure" in f for f in findings))
        self.assertTrue(any("M_DP_DEMO," in f for f in findings))

    def test_names_in_strings_comments_and_private_demo_members_pass(self) -> None:
        production = {"src/modules/M_Core.bas": (
            "Private Const TARGET As String = \"DP_Demo_Ensure\" 'DP_Demo_Ensure by name\n"
            "Sub A()\n    Application.Run \"M_DP_DEMO.DEMO_COLOR\"\n    DP_Demo_Helper\nEnd Sub\n")}
        self.assertEqual(check_source.demo_references_in_production(production, self.DEMO), [])


class StaleDateTests(unittest.TestCase):
    """A procedure whose code changed must carry a later Updated date (#15, #305)."""

    def test_fixtures(self) -> None:
        for name, (expected, phrase, before, after) in jumps.stale_fixtures().items():
            with self.subTest(name=name):
                report = jumps.stale_result(before, after)
                self.assertEqual(report["status"], expected, report["findings"])
                if phrase:
                    self.assertIn(phrase, report["findings"][0]["message"])

    def test_restyle_forms_compare_equal(self) -> None:
        def body(statements: str) -> str:
            source = f"Sub A(x As Long)\n{statements}\nEnd Sub\n"
            return jumps.procedure_fingerprints(source)["sub a"][0][1]

        self.assertEqual(body('    Dim s As String\n    s = Left("ab", 1): Exit Sub'),
                         body('    Dim Text As String\n    Text = VBA.Left$("ab", 1)\n    Exit Sub'))
        self.assertNotEqual(body('    x = Left("ab", 1)'), body('    x = Left("AB", 1)'))
        self.assertNotEqual(body("    mCount = 1"), body("    mTotal = 1"))

    def test_removed_or_moved_procedures_are_not_compared(self) -> None:
        base = jumps.documented_component(jumps.documented_procedure("Public Sub First()", "RUN IT"))
        self.assertEqual(jumps.stale_result(base, jumps.documented_component())["status"], "pass")

    def test_unresolvable_base_fails_the_gate(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            jumps.init_repo(root, jumps.documented_component())
            with self.assertRaises(RuntimeError):
                jumps.run_check(root, base="no-such-revision")
            self.assertEqual(jumps.main(["--root", str(root), "--base", "no-such-revision"]), 2)


class ConditionalTests(unittest.TestCase):
    def test_alternative_procedure_declarations(self) -> None:
        source = ('#If VBA7 Then\nPrivate Sub Test(ByVal p As LongPtr)\n'
                  '#Else\nPrivate Sub Test(ByVal p As Long)\n#End If\n'
                  'On Error GoTo Handler\nHandler:\nEnd Sub\n')
        sources, findings = conditionals.reachable_sources("test.bas", source)
        self.assertEqual(findings, [])
        for text in sources.values():
            self.assertEqual(jumps.analyze_component("test.bas", text), [])

    def test_windows_mac_branch_and_bad_reachable_declare(self) -> None:
        source = '#If Mac Then\nDeclare Sub MacOnly Lib "x" ()\n#Else\nDeclare Sub Bad Lib "x" ()\n#End If'
        findings = conditionals.analyze_component("test.bas", source)
        self.assertTrue(any(f.get("line") == 4 for f in findings))
        self.assertFalse(any(f.get("line") == 2 for f in findings))
        self.assertEqual(conditionals.analyze_component(
            "test.bas", source.replace('Declare Sub Bad', 'Declare PtrSafe Sub Bad')), [])

    def test_cross_procedure_jump_still_fails(self) -> None:
        source = 'Sub A()\nGoTo Other\nEnd Sub\nSub B()\nOther:\nEnd Sub'
        self.assertTrue(jumps.analyze_component("test.bas", source))

    def test_split_signature_header_is_checked_once(self) -> None:
        documented = jumps.documented_component(jumps.documented_procedure(
            "#If VBA7 Then\nPublic Sub Test(ByVal p As LongPtr)\n#Else\n"
            "Public Sub Test(ByVal p As Long)\n#End If", "RUN THE TEST"))
        sources, findings = conditionals.reachable_sources("test.bas", documented)
        self.assertEqual(findings, [])
        self.assertEqual(jumps.header_findings("test.bas", documented, sources), [])
        undocumented = documented[: documented.index("\n'\n", documented.index("#End If"))] + (
            "\n    Exit Sub\nEnd Sub\n")
        sources, _ = conditionals.reachable_sources("test.bas", undocumented)
        missing = jumps.header_findings("test.bas", undocumented, sources)
        self.assertEqual([f["message"] for f in missing], ["Procedure Test has no documentation header."])

    def test_document_module_may_use_module_header(self) -> None:
        source = jumps.documented_component().replace(
            'Attribute VB_Name = "Fixture"\n',
            'Attribute VB_Name = "Fixture"\nAttribute VB_PredeclaredId = True\n')
        sources, _ = conditionals.reachable_sources("Fixture.cls", source)
        self.assertEqual(jumps.header_findings("Fixture.cls", source, sources), [])
        plain = source.replace("Attribute VB_PredeclaredId = True\n", "")
        sources, _ = conditionals.reachable_sources("Fixture.cls", plain)
        self.assertTrue(jumps.header_findings("Fixture.cls", plain, sources))

    def test_ribbon_rejects_dtd(self) -> None:
        with self.assertRaises(ValueError):
            check_source.ribbon_callbacks(b'<!DOCTYPE x [<!ENTITY y "hello">]><x/>')
        self.assertEqual(check_source.ribbon_callbacks(b'<button onAction="Run"/>'), ["Run"])


def write_clean_package(path: Path, *, creator: str = "") -> None:
    """A minimal synthetic package; not an Office certification."""
    core = ('<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/'
            'core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">'
            + (f"<dc:creator>{creator}</dc:creator>" if creator else "") + "</cp:coreProperties>")
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/'
                         '2006/content-types"/>')
        archive.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/'
                         'spreadsheetml/2006/main"/>')
        archive.writestr("docProps/core.xml", core)


class ReleaseTests(unittest.TestCase):
    def test_release_validator_expects_every_static_gate(self) -> None:
        self.assertEqual(check_release.STATIC_CHECKS, check.gate_names())

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        for args in (("init", "-q"), ("config", "user.name", "Fixture"),
                     ("config", "user.email", "fixture@example.invalid")):
            self.git(*args)
        (self.root / "VERSION").write_text("1.2.3\n")
        (self.root / "CHANGELOG.md").write_text("## [1.2.3] - 2026-10-01\n")
        self.git("add", ".")
        self.git("commit", "-qm", "fixture")
        self.sha = self.git("rev-parse", "HEAD").strip()
        self.git("update-ref", "refs/remotes/origin/main", self.sha)
        self.git("tag", "-a", "v1.2.3", "-m", "fixture")
        self.record: dict[str, Any] = {"schema_version": 1, "candidate_sha": self.sha,
                       "version": "1.2.3", "tag": "v1.2.3", "assets": [],
                       "manual": {name: {"status": "PASS", "detail": "Synthetic fixture"}
                                  for name in check_release.MANUAL}}
        for host, filename in (("xlam", "DATETIMEPICKER.v1.2.3.xlam"),
                               ("xlsm", "DATETIMEPICKER-demo-v1.2.3.xlsm")):
            write_clean_package(self.root / filename)
            data = (self.root / filename).read_bytes()
            pack = {"state": "PASS", "run": 10, "passed": 10, "failed": 0,
                    "cleanup_failures": 0, "expected_run": 10, "suites": 2, "expected_suites": 2}
            self.record["assets"].append({"host": host, "filename": filename,
                "size": len(data), "sha256": hashlib.sha256(data).hexdigest(),
                "candidate_sha": self.sha, "compile": "PASS", "standard": pack,
                "ui_smoke": copy.deepcopy(pack), "environment": {k: "fixture" for k in
                ("excel", "windows", "bitness", "scaling", "monitors", "load_mode", "other_addins")}})
        self.static: dict[str, Any] = {"status": "pass", "candidate_sha": self.sha, "dirty": False,
                       "mode": "committed", "checks": [{"name": name, "exit_code": 0}
                                                         for name in check_release.STATIC_CHECKS]}

    def git(self, *args: str) -> str:
        return subprocess.run(["git", "-C", str(self.root), *args], check=True,
                              capture_output=True, text=True).stdout

    def validate(self) -> dict[str, Any]:
        return check_release.validate(self.root, self.record, self.root, self.static, True)

    def test_valid_and_accepted_gap_are_distinct(self) -> None:
        self.assertEqual(self.validate()["status"], "pass")
        item = self.record["manual"]["grid-ownership"]
        item.update(status="NOT RUN", detail="Explicit gap")
        with self.assertRaisesRegex(ValueError, "accepted"):
            self.validate()
        item["accepted_by"] = "Maintainer"
        self.assertEqual(self.validate()["status"], "pass_with_limitations")
        item["status"] = "FAIL"
        with self.assertRaisesRegex(ValueError, "failure"):
            self.validate()

    def test_modified_asset_fails(self) -> None:
        path = self.root / self.record["assets"][0]["filename"]
        path.write_bytes(b"x" * path.stat().st_size)
        with self.assertRaisesRegex(ValueError, "SHA-256"):
            self.validate()

    def test_package_with_build_metadata_fails(self) -> None:
        asset = self.record["assets"][0]
        path = self.root / asset["filename"]
        write_clean_package(path, creator="Someone")
        data = path.read_bytes()
        asset.update(size=len(data), sha256=hashlib.sha256(data).hexdigest())
        with self.assertRaisesRegex(ValueError, "build-machine metadata"):
            self.validate()

    def test_package_that_is_not_an_office_file_fails(self) -> None:
        asset = self.record["assets"][1]
        path = self.root / asset["filename"]
        path.write_bytes(b"Synthetic bytes")
        asset.update(size=15, sha256=hashlib.sha256(b"Synthetic bytes").hexdigest())
        with self.assertRaisesRegex(ValueError, "not a readable Office package"):
            self.validate()

    def test_preparation_does_not_invent_excel_results(self) -> None:
        record = check_release.prepare(self.root, self.sha, self.root)
        self.assertEqual(record["assets"][0]["compile"], "NOT RUN")
        self.assertEqual(record["assets"][1]["ui_smoke"]["state"], "NOT RUN")
        with self.assertRaisesRegex(ValueError, "compile"):
            check_release.validate(self.root, record, self.root, self.static)

    def test_missing_static_gate_fails(self) -> None:
        self.static["checks"].pop()
        with self.assertRaisesRegex(ValueError, "incomplete"):
            self.validate()

    def test_incomplete_regression_fails(self) -> None:
        self.record["assets"][1]["ui_smoke"]["expected_run"] += 1
        with self.assertRaisesRegex(ValueError, "incomplete"):
            self.validate()

    def test_stale_or_dirty_static_report_fails(self) -> None:
        for key, value in (("candidate_sha", "0" * 40), ("dirty", True), ("mode", "working-tree")):
            original = self.static[key]
            self.static[key] = value
            with self.assertRaisesRegex(ValueError, "Static report"):
                self.validate()
            self.static[key] = original

    def test_wrong_tag_fails(self) -> None:
        self.git("tag", "-d", "v1.2.3")
        self.git("tag", "v1.2.3")
        with self.assertRaisesRegex(ValueError, "Annotated"):
            self.validate()

    def test_unmerged_candidate_fails_even_when_tagged(self) -> None:
        self.git("commit", "--allow-empty", "-qm", "unmerged candidate")
        unmerged = self.git("rev-parse", "HEAD").strip()
        self.git("tag", "-fa", "v1.2.3", "-m", "unmerged candidate")
        self.record["candidate_sha"] = unmerged
        self.static["candidate_sha"] = unmerged
        for asset in self.record["assets"]:
            asset["candidate_sha"] = unmerged
        with self.assertRaisesRegex(ValueError, "reachable from fetched origin/main"):
            self.validate()


if __name__ == "__main__":
    unittest.main()
