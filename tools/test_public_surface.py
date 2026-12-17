"""Offline fixtures for the public-surface classification gate."""
import copy
import unittest
from typing import Any

import check_public_surface as surface

FACADE = "src/modules/M_Fac.bas"
FACADE_SOURCE = """Attribute VB_Name = "M_Fac"
Option Explicit
    Public Enum DP_Mode
        DP_Mode_A = 0 'First
    End Enum
Public Sub DP_Open()
    M_Impl.DP_Open_Impl
End Sub
Public Function DP_Get( _
    ByVal Mode As DP_Mode) As Long
    DP_Get = M_Impl.DP_Get_Impl(Mode)
End Function
Public Sub Ribbon_Open(ByVal control As IRibbonControl)
    M_Impl.Ribbon_Open_Impl control
End Sub
Public Sub DP_Click()
    M_Impl.DP_Click_Impl
End Sub
"""
IMPL = "src/modules/M_Impl.bas"
IMPL_SOURCE = """Attribute VB_Name = "M_Impl"
Option Explicit
Option Private Module
    Public Const DP_LIMIT As Long = 5 'Limit
Public Sub DP_Open_Impl()
End Sub
Public Function DP_Get_Impl(ByVal Mode As DP_Mode) As Long
End Function
Public Sub Ribbon_Open_Impl(ByVal control As IRibbonControl)
End Sub
Public Sub DP_Click_Impl()
End Sub
Public Sub M_Area_Test_Reset()
End Sub
Private Sub Wire()
    Dim MacroName As String
    MacroName = M_GetQualifiedMacroName("DP_Click")
End Sub
Private Function M_GetQualifiedMacroName(ByVal ProcedureName As String) As String
End Function
"""
FORM_SOURCE = """VERSION 5.00
Attribute VB_Name = "UF_X"
Attribute VB_Exposed = False
Option Explicit
Public Sub UF_Do()
    Debug.Print DP_LIMIT
End Sub
"""
TEST_SOURCE = """Attribute VB_Name = "M_T"
Option Explicit
Private Sub Run()
    M_Area_Test_Reset
End Sub
"""
README = """# API
<!-- public-surface:supported -->
| `DP_Open` | `Sub` |
| `DP_Get` | `Function` |
`DP_Mode`
<!-- /public-surface:supported -->
<!-- public-surface:callback -->
`Ribbon_Open` `DP_Click`
<!-- /public-surface:callback -->
"""
RIBBON = b'<customUI><button id="b" onAction="Ribbon_Open"/></customUI>'


def entry(name: str, kind: str, classification: str, channels: list[str], signature: str,
          module: str = "M_Fac", **extra: Any) -> dict[str, Any]:
    return {"name": name, "module": module, "kind": kind, "classification": classification,
            "channels": channels, "signatures": [signature], **extra}


MANIFEST: dict[str, Any] = {"schema_version": 1, "facade": FACADE, "symbols": [
    entry("DP_LIMIT", "Const", "internal", ["project-internal"], "Const DP_LIMIT As Long = 5", "M_Impl"),
    entry("DP_Mode", "Enum", "supported", ["direct-vba", "project-internal"], "Enum DP_Mode",
          members=["DP_Mode_A = 0"]),
    entry("DP_Open", "Sub", "supported", ["direct-vba", "macro-dialog"], "Sub DP_Open()"),
    entry("DP_Open_Impl", "Sub", "internal", ["project-internal"], "Sub DP_Open_Impl()", "M_Impl"),
    entry("DP_Get", "Function", "supported", ["direct-vba"], "Function DP_Get(ByVal Mode As DP_Mode) As Long"),
    entry("DP_Get_Impl", "Function", "internal", ["project-internal"],
          "Function DP_Get_Impl(ByVal Mode As DP_Mode) As Long", "M_Impl"),
    entry("Ribbon_Open", "Sub", "callback", ["ribbon-onaction"],
          "Sub Ribbon_Open(ByVal control As IRibbonControl)"),
    entry("Ribbon_Open_Impl", "Sub", "internal", ["project-internal"],
          "Sub Ribbon_Open_Impl(ByVal control As IRibbonControl)", "M_Impl"),
    entry("DP_Click", "Sub", "callback", ["onaction", "macro-dialog"], "Sub DP_Click()"),
    entry("DP_Click_Impl", "Sub", "internal", ["project-internal"], "Sub DP_Click_Impl()", "M_Impl"),
    entry("M_Area_Test_Reset", "Sub", "internal", ["test-harness"], "Sub M_Area_Test_Reset()", "M_Impl"),
]}


class PublicSurfaceTests(unittest.TestCase):
    def run_case(self, *, files: dict[str, str] | None = None, manifest: dict[str, Any] | None = None,
                 readme: str = README, ribbon: bytes = RIBBON) -> list[str]:
        project = {FACADE: FACADE_SOURCE, IMPL: IMPL_SOURCE, "src/forms/UF_X.frm": FORM_SOURCE,
                   "test/M_T.bas": TEST_SOURCE}
        project.update(files or {})
        report = surface.analyze(project, manifest or MANIFEST, ribbon, readme)
        findings: list[str] = report["findings"]
        return findings

    def assertFinding(self, findings: list[str], text: str) -> None:
        self.assertTrue(any(text in f for f in findings), f"{text!r} not in {findings}")

    def changed(self, name: str, **fields: Any) -> dict[str, Any]:
        manifest = copy.deepcopy(MANIFEST)
        for item in manifest["symbols"]:
            if item["name"] == name:
                item.update(fields)
        return manifest

    def test_classified_fixture_passes(self) -> None:
        self.assertEqual(self.run_case(), [])

    def test_unclassified_addition_fails(self) -> None:
        source = FACADE_SOURCE + "Public Function DP_New() As Long\nEnd Function\n"
        self.assertFinding(self.run_case(files={FACADE: source}), "DP_New is not classified")

    def test_implicit_visibility_fails(self) -> None:
        source = FACADE_SOURCE + "Sub DP_Implicit()\nEnd Sub\n"
        self.assertFinding(self.run_case(files={FACADE: source}), "implicit visibility")

    def test_supported_signature_change_fails(self) -> None:
        source = FACADE_SOURCE.replace("Public Sub DP_Open()", "Public Sub DP_Open(ByVal Force As Boolean)")
        findings = self.run_case(files={FACADE: source})
        self.assertFinding(findings, "incompatible supported change")
        self.assertFinding(findings, "DP_Open: channel macro-dialog is recorded but absent")

    def test_supported_enum_member_change_fails(self) -> None:
        source = FACADE_SOURCE.replace("DP_Mode_A = 0", "DP_Mode_A = 1")
        self.assertFinding(self.run_case(files={FACADE: source}), "DP_Mode signature differs")

    def test_removed_supported_symbol_fails(self) -> None:
        source = FACADE_SOURCE.replace("Public Sub DP_Open()\n    M_Impl.DP_Open_Impl\nEnd Sub\n", "")
        self.assertFinding(self.run_case(files={FACADE: source}), "no longer declared (incompatible")

    def test_orphaned_ribbon_callback_fails(self) -> None:
        findings = self.run_case(ribbon=b"<customUI/>")
        self.assertFinding(findings, "orphaned callback")
        self.assertFinding(findings, "Ribbon_Open: channel ribbon-onaction is recorded but absent")

    def test_unbound_ribbon_name_fails(self) -> None:
        ribbon = b'<customUI><button onAction="Ribbon_Open"/><button onAction="Ribbon_Gone"/></customUI>'
        self.assertFinding(self.run_case(ribbon=ribbon), "Ribbon callback has no public procedure: ribbon_gone")

    def test_by_name_dispatch_must_be_declared(self) -> None:
        manifest = self.changed("DP_Click", classification="internal", channels=["macro-dialog"],
                                pending="#55")
        readme = README.replace("`DP_Click`", "")
        self.assertFinding(self.run_case(manifest=manifest, readme=readme), "dispatched by name but declares no")

    def test_demo_targets_need_a_demo_procedure_and_a_production_name(self) -> None:
        demo = "demo/M_Demo.bas"
        impl = IMPL_SOURCE + ('Private Sub Show()\n    Application.Run M_GetQualifiedMacroName("DP_Demo_Show")\n'
                              'End Sub\n')
        files = {IMPL: impl, demo: "Option Explicit\nPublic Sub DP_Demo_Show()\nEnd Sub\n"}
        self.assertFinding(self.run_case(files=files),
                           "Name dispatched by production code has no public procedure: dp_demo_show")
        manifest = copy.deepcopy(MANIFEST)
        manifest["demo_targets"] = {"DP_Demo_Show": demo}
        self.assertEqual(self.run_case(files=files, manifest=manifest), [])
        files[demo] = "Option Explicit\nPrivate Sub DP_Demo_Show()\nEnd Sub\n"
        self.assertFinding(self.run_case(files=files, manifest=manifest),
                           "Demo target DP_Demo_Show is not a public procedure")
        manifest["demo_targets"] = {"DP_Demo_Gone": demo}
        self.assertFinding(self.run_case(manifest=manifest),
                           "Demo target DP_Demo_Gone is not named by production code")
        manifest["demo_targets"] = {"DP_Open_Impl": demo}
        self.assertFinding(self.run_case(manifest=manifest), "is a production symbol")

    def test_test_seam_must_be_internal(self) -> None:
        manifest = self.changed("M_Area_Test_Reset", classification="supported",
                                channels=["direct-vba", "test-harness"])
        readme = README.replace("`DP_Mode`", "`DP_Mode` `M_Area_Test_Reset`")
        self.assertFinding(self.run_case(manifest=manifest, readme=readme), "test seam and must be internal")

    def test_internal_macro_needs_pending_issue(self) -> None:
        manifest = self.changed("DP_Open", classification="internal", channels=["macro-dialog"])
        self.assertFinding(self.run_case(manifest=manifest), "reachable from Alt+F8")
        pending = self.changed("DP_Open", classification="internal", channels=["macro-dialog"], pending="#55")
        self.assertNotIn(True, ["reachable from Alt+F8" in f for f in self.run_case(manifest=pending)])
        stale = self.changed("DP_Open_Impl", pending="#55")
        self.assertFinding(self.run_case(manifest=stale), "'pending' is only for internal symbols")

    def test_computed_channel_must_match(self) -> None:
        manifest = self.changed("DP_Open", channels=["direct-vba", "macro-dialog", "project-internal"])
        self.assertFinding(self.run_case(manifest=manifest), "project-internal is recorded but absent")
        manifest = self.changed("DP_LIMIT", channels=[])
        self.assertFinding(self.run_case(manifest=manifest), "project-internal is present in source but missing")

    def test_supported_signature_needs_supported_types(self) -> None:
        manifest = self.changed("DP_Mode", classification="internal", channels=[])
        readme = README.replace("`DP_Mode`", "")
        self.assertFinding(self.run_case(manifest=manifest, readme=readme), "uses DP_Mode, which must also be")

    def test_readme_lists_must_match(self) -> None:
        self.assertFinding(self.run_case(readme=README.replace("`DP_Get`", "")),
                           "supported block differs from the manifest: missing ['DP_Get']")
        self.assertFinding(self.run_case(readme="# API\n"), "no public-surface:callback block")

    def run_docs(self, docs: dict[str, str]) -> list[str]:
        project = {FACADE: FACADE_SOURCE, IMPL: IMPL_SOURCE, "src/forms/UF_X.frm": FORM_SOURCE,
                   "test/M_T.bas": TEST_SOURCE}
        report = surface.analyze(project, MANIFEST, RIBBON, README, {"README.md": README, **docs})
        return [str(f) for f in report["findings"]]

    def test_documented_symbols_must_exist(self) -> None:
        self.assertEqual(self.run_docs({"docs/A.md": "Call `DP_Open`, then `M_Impl.DP_Get_Impl`.\n"}), [])
        self.assertFinding(self.run_docs({"docs/A.md": "Call `DP_Removed`.\n"}),
                           "docs/A.md:1: DP_Removed is not in the VBA code")
        self.assertFinding(self.run_docs({"docs/A.md": "Line one\n    DP_Opened\n"}),
                           "docs/A.md:2: DP_Opened is not in the VBA code")

    def test_documented_symbol_in_a_comment_only_fails(self) -> None:
        project = {FACADE: FACADE_SOURCE, IMPL: IMPL_SOURCE + "' DP_Ghost was removed\nRem DP_Spirit too\n",
                   "src/forms/UF_X.frm": FORM_SOURCE, "test/M_T.bas": TEST_SOURCE}
        report = surface.analyze(project, MANIFEST, RIBBON, README,
                                 {"docs/A.md": "`DP_Ghost` and `DP_Spirit`\n"})
        self.assertFinding([str(f) for f in report["findings"]], "DP_Ghost is not in the VBA code")
        self.assertFinding([str(f) for f in report["findings"]], "DP_Spirit is not in the VBA code")

    def test_documented_prefix_file_name_and_history(self) -> None:
        self.assertEqual(self.run_docs({"docs/A.md": "The `DP_Get*` and `M_Area_Test_*` procedures.\n"}), [])
        self.assertFinding(self.run_docs({"docs/A.md": "The `DP_Lost*` procedures.\n"}),
                           "no VBA name starts with DP_Lost")
        self.assertEqual(self.run_docs({"docs/A.md": "See `assets/DP_Icon_64.png`.\n"}), [])
        self.assertEqual(self.run_docs({"CHANGELOG.md": "Removed `DP_Removed`.\n"}), [])
        self.assertEqual(self.run_docs({"docs/A.md": "See https://example.invalid/DP_Removed and #DP_Removed.\n"}),
                         [])
        self.assertEqual(self.run_docs({"docs/A.md": "[guide](docs/DP_Removed.md#DP_Removed) <http://x.invalid/DP_Gone>\n"}),
                         [])

    def test_documented_symbols_compare_case_insensitively(self) -> None:
        self.assertEqual(self.run_docs({"docs/A.md": "`DP_OPEN`, `Dp_Open` and `DP_OPEN_IMP*`.\n"}), [])
        self.assertFinding(self.run_docs({"docs/A.md": "`Dp_Removed`\n"}), "Dp_Removed is not in the VBA code")
        self.assertEqual(self.run_docs({"docs/A.md": "images/ (dp_removed_icon, dp_gone)\n"}), [])
        self.assertFinding(self.run_docs({"docs/A.md": "`DP_LOST*`\n"}), "no VBA name starts with DP_LOST")

    def test_documented_symbol_emphasis_is_not_a_wildcard(self) -> None:
        for text in ("*DP_Ope*", "**DP_Ope**", "_DP_Ope_", "__DP_Ope__"):
            with self.subTest(text=text):
                self.assertFinding(self.run_docs({"docs/A.md": f"See {text} here.\n"}),
                                   "DP_Ope is not in the VBA code")
        self.assertEqual(self.run_docs({"docs/A.md": "See *DP_Open*, **DP_Get** and _DP_Open_.\n"}), [])
        self.assertEqual(self.run_docs({"docs/A.md": "Run TST_DP_Unknown_Thing and `TST_DP_Open*`.\n"}),
                         ["docs/A.md:1: TST_DP_Unknown_Thing is not in the VBA code of src/, test/ or demo/",
                          "docs/A.md:1: no VBA name starts with TST_DP_Open (named as TST_DP_Open*)"])

    def test_documented_qualified_member_is_checked(self) -> None:
        self.assertEqual(self.run_docs({"docs/A.md": "Run `\"M_Impl.DP_Open_Impl\"`.\n"}), [])
        self.assertFinding(self.run_docs({"docs/A.md": "Run `\"M_Impl.DP_Missing_Probe\"`.\n"}),
                           "DP_Missing_Probe is not in the VBA code")
        self.assertFinding(self.run_docs({"docs/A.md": "Call M_Gone.DP_Open_Impl.\n"}),
                           "M_Gone is not in the VBA code")

    def run_claims(self, docs: dict[str, str], manifest: dict[str, Any] | None = None,
                   wrapper: str = "2026-01-01", impl: str = "2026-02-01") -> list[str]:
        facade = FACADE_SOURCE.replace("Public Sub DP_Open()\n",
                                       f"Public Sub DP_Open()\n'\n' Author: A\n' Updated: {wrapper}\n'\n")
        implementation = IMPL_SOURCE.replace("Public Sub DP_Open_Impl()\n",
                                             f"Public Sub DP_Open_Impl()\n'\n' Author: A\n' Updated: {impl}\n'\n")
        project = {FACADE: facade, IMPL: implementation, "src/forms/UF_X.frm": FORM_SOURCE,
                   "test/M_T.bas": TEST_SOURCE}
        report = surface.analyze(project, manifest or MANIFEST, RIBBON, "", {"README.md": README, **docs})
        return [str(f) for f in report["findings"] if "public-surface:" not in str(f)]

    def test_claims_need_the_current_contract_date(self) -> None:
        findings = self.run_claims({"docs/A.md": "Intro\n`DP_Open` opens the picker.\n"})
        self.assertEqual(findings, [
            "src/public-surface.json: DP_Open: docs_contract is missing but the contract is dated 2026-02-01 "
            "(DP_Open_Impl Updated); check the claims at README.md:3; docs/A.md:2, then set docs_contract to "
            "2026-02-01"])
        self.assertEqual(self.run_claims({}, self.changed("DP_Open", docs_contract="2026-02-01")), [])
        self.assertFinding(self.run_claims({}, self.changed("DP_Open", docs_contract="2026-01-01")),
                           "DP_Open: docs_contract is 2026-01-01 but the contract is dated 2026-02-01")

    def test_claim_contract_is_the_later_of_wrapper_and_impl(self) -> None:
        pinned = self.changed("DP_Open", docs_contract="2026-02-01")
        self.assertFinding(self.run_claims({}, pinned, wrapper="2026-03-01"),
                           "the contract is dated 2026-03-01 (DP_Open Updated)")
        self.assertEqual(self.run_claims({}, self.changed("DP_Open", docs_contract="2026-03-01"),
                                         wrapper="2026-03-01"), [])

    def test_claim_on_an_internal_procedure_uses_its_own_date(self) -> None:
        docs = {"docs/A.md": "`DP_Open_Impl` does the work.\n"}
        manifest = self.changed("DP_Open", docs_contract="2026-02-01")
        self.assertFinding(self.run_claims(docs, manifest),
                           "DP_Open_Impl: docs_contract is missing but the contract is dated 2026-02-01 "
                           "(DP_Open_Impl Updated); check the claims at docs/A.md:1")
        for item in manifest["symbols"]:
            if item["name"] == "DP_Open_Impl":
                item["docs_contract"] = "2026-02-01"
        self.assertEqual(self.run_claims(docs, manifest), [])

    def test_claim_pin_rules(self) -> None:
        pinned = self.changed("DP_Open", docs_contract="2026-02-01")
        for item in pinned["symbols"]:
            if item["name"] in ("DP_Click_Impl", "DP_LIMIT"):
                item["docs_contract"] = "2026-02-01"
        findings = self.run_claims({"docs/A.md": "`DP_LIMIT` caps it.\n"}, pinned)
        self.assertFinding(findings, "DP_Click_Impl: no Markdown names it; remove docs_contract")
        self.assertFinding(findings, "DP_LIMIT: docs_contract is only for procedures")
        self.assertFinding(self.run_claims({}, self.changed("DP_Open", docs_contract="Feb 2026")),
                           "DP_Open: docs_contract must be a YYYY-MM-DD date, not 'Feb 2026'")

    def test_claims_skip_prefixes_history_and_undated_procedures(self) -> None:
        readme_only = {"README.md": ""}
        self.assertEqual(self.run_claims({**readme_only, "docs/A.md": "The `DP_Op*` procedures.\n",
                                          "CHANGELOG.md": "Changed `DP_Open`.\n"}), [])
        # DP_Get has no Updated line in the fixture: the banner check reports that, not this one.
        self.assertEqual(self.run_claims({**readme_only, "docs/A.md": "`DP_Get` returns the mode.\n"}), [])

    def test_claim_contract_takes_the_latest_conditional_definition(self) -> None:
        source = IMPL_SOURCE.replace("Public Sub DP_Click_Impl()\nEnd Sub\n", (
            "#If Mac Then\nPublic Sub DP_Click_Impl()\n'\n' UPDATED\n'   2026-04-01\n'\nEnd Sub\n"
            "#Else\nPublic Sub DP_Click_Impl()\n'\n' Author: A\n' Updated: 2026-05-01\n'\nEnd Sub\n#End If\n"))
        self.assertEqual(surface.contract_dates({IMPL: source})["dp_click_impl"], "2026-05-01")

    def test_implementation_modules_need_option_private_module(self) -> None:
        implementation = 'Attribute VB_Name = "M_Other"\nOption Explicit\nPrivate Sub Work()\nEnd Sub\n'
        findings = self.run_case(files={"src/modules/M_Other.bas": implementation})
        self.assertFinding(findings, "M_Other.bas: implementation modules must use Option Private Module")
        private = implementation.replace("Option Explicit\n", "Option Explicit\nOption Private Module\n")
        self.assertEqual(self.run_case(files={"src/modules/M_Other.bas": private}), [])
        facade = FACADE_SOURCE.replace("Option Explicit\n", "Option Explicit\nOption Private Module\n")
        self.assertFinding(self.run_case(files={FACADE: facade}), "facade must not use Option Private Module")

    def test_private_module_procedure_is_not_a_macro(self) -> None:
        implementation = ('Attribute VB_Name = "M_Other"\nOption Explicit\nOption Private Module\n'
                          "Public Sub M_Other_Run()\nEnd Sub\n")
        manifest = copy.deepcopy(MANIFEST)
        manifest["symbols"].append({"name": "M_Other_Run", "module": "M_Other", "kind": "Sub",
                                    "classification": "internal", "channels": [],
                                    "signatures": ["Sub M_Other_Run()"]})
        self.assertEqual(self.run_case(files={"src/modules/M_Other.bas": implementation}, manifest=manifest), [])

    def test_exposed_object_component_cannot_declare_public_members(self) -> None:
        form = FORM_SOURCE.replace("VB_Exposed = False", "VB_Exposed = True")
        self.assertFinding(self.run_case(files={"src/forms/UF_X.frm": form}), "declares public members: UF_Do")

    def test_string_values_are_not_normalized(self) -> None:
        self.assertEqual(surface.normalize('Const T As String = "Date  /  Time" \'x'),
                         'Const T As String = "Date  /  Time" \'x')
        self.assertEqual(surface.normalize('Sub X( Optional ByVal S As String = "a ,b( c" )'),
                         'Sub X(Optional ByVal S As String = "a ,b( c")')
        source = IMPL_SOURCE + '    Public Const DP_TITLE As String = "A / B" \'Title\n'
        manifest = copy.deepcopy(MANIFEST)
        manifest["symbols"].append(entry("DP_TITLE", "Const", "internal", [], 'Const DP_TITLE As String = "A / B"',
                                         "M_Impl"))
        self.assertEqual(self.run_case(files={IMPL: source}, manifest=manifest), [])
        changed = source.replace('"A / B"', '"A  /  B"')
        self.assertFinding(self.run_case(files={IMPL: changed}, manifest=manifest), "DP_TITLE signature differs")

    def test_conditional_declarations_merge(self) -> None:
        source = FACADE_SOURCE + ("#If VBA7 Then\nPublic Function DP_Hwnd() As LongPtr\nEnd Function\n"
                                  "#Else\nPublic Function DP_Hwnd() As Long\nEnd Function\n#End If\n")
        component = surface.parse_component(FACADE, source)
        hwnd = [s for s in component.symbols if s.name == "DP_Hwnd"]
        self.assertEqual(len(hwnd), 1)
        self.assertEqual(hwnd[0].signatures, ["Function DP_Hwnd() As Long", "Function DP_Hwnd() As LongPtr"])

    def test_conditional_headers_with_shared_body_are_all_compared(self) -> None:
        header = "Public Function DP_Get( _\n    ByVal Mode As DP_Mode) As Long\n"
        alternate = ("#If Win64 Then\n" + header + "#Else\nPublic Function DP_Get(ByVal Mode As Long) As Long\n"
                     "#End If\n")
        source = FACADE_SOURCE.replace(header, alternate)
        self.assertFinding(self.run_case(files={FACADE: source}), "DP_Get signature differs")
        component = surface.parse_component(FACADE, source)
        get = [s for s in component.symbols if s.name == "DP_Get"][0]
        self.assertEqual(get.signatures, ["Function DP_Get(ByVal Mode As DP_Mode) As Long",
                                          "Function DP_Get(ByVal Mode As Long) As Long"])
        body = IMPL_SOURCE.replace("Public Sub DP_Open_Impl()\nEnd Sub\n",
                                   "Public Sub DP_Open_Impl()\n    Dim X As Long\nEnd Sub\n")
        self.assertEqual(self.run_case(files={IMPL: body}), [])

    def test_conditional_enum_and_type_members_are_all_compared(self) -> None:
        enum = "    Public Enum DP_Mode\n        DP_Mode_A = 0 'First\n    End Enum\n"
        alternate = ("#If Win64 Then\n" + enum + "#Else\n" + enum.replace("= 0", "= 99") + "#End If\n")
        self.assertFinding(self.run_case(files={FACADE: FACADE_SOURCE.replace(enum, alternate)}),
                           "DP_Mode signature differs")
        same = "#If Win64 Then\n" + enum + "#Else\n" + enum + "#End If\n"
        self.assertEqual(self.run_case(files={FACADE: FACADE_SOURCE.replace(enum, same)}), [])

    def test_conditional_member_order_is_compared(self) -> None:
        enum = "    Public Enum DP_Mode\n        DP_Mode_A = 0 'First\n    End Enum\n"
        two = "    Public Enum DP_Mode\n        DP_Mode_A\n        DP_Mode_B\n    End Enum\n"
        reordered = two.replace("DP_Mode_A\n        DP_Mode_B", "DP_Mode_B\n        DP_Mode_A")
        manifest = self.changed("DP_Mode", members=["DP_Mode_A", "DP_Mode_B"])
        plain = FACADE_SOURCE.replace(enum, two)
        self.assertEqual(self.run_case(files={FACADE: plain}, manifest=manifest), [])
        source = FACADE_SOURCE.replace(enum, "#If Win64 Then\n" + reordered + "#Else\n" + two + "#End If\n")
        self.assertFinding(self.run_case(files={FACADE: source}, manifest=manifest), "DP_Mode signature differs")
        recorded = self.changed("DP_Mode", members=["DP_Mode_A", "DP_Mode_B"],
                                member_variants=[["DP_Mode_B", "DP_Mode_A"]])
        self.assertEqual(self.run_case(files={FACADE: source}, manifest=recorded), [])

    def test_unmodeled_conditional_symbol_is_reported(self) -> None:
        source = FACADE_SOURCE + "#If DEBUG_BUILD Then\nPublic Sub DP_Debug()\nEnd Sub\n#End If\n"
        findings = self.run_case(files={FACADE: source})
        self.assertTrue(any("M_Fac.bas:" in f and "DEBUG_BUILD" in f for f in findings), findings)

    def test_dispatched_names_resolve_constants_and_literals(self) -> None:
        source = ('Const TICK As String = "M_Tick"\nx = M_GetQualifiedMacroName(TICK)\n'
                  "Application.OnKey \"^+d\", \"'Book.xlsm'!DP_Key\"\n.OnAction = \"DP_Menu\"\n")
        self.assertEqual(surface.dispatched_names(source), {"M_Tick", "DP_Key", "DP_Menu"})

    def test_facade_holds_no_implementation(self) -> None:
        for declaration, expected in (
                ("    Private Declare PtrSafe Function GetTick Lib \"kernel32\" () As Long\n", "Declare PtrSafe"),
                ("    Private mCache As Object 'Cache\n", "Private mCache"),
                ("    Public Const DP_EXTRA As Long = 1 'Extra\n", "Public Const DP_EXTRA"),
                ("    Private Type DP_Hidden\n        A As Long\n    End Type\n", "move DP_Hidden"),
                ("Private Sub Helper()\nEnd Sub\n", "move Helper")):
            source = FACADE_SOURCE.replace("Option Explicit\n", "Option Explicit\n" + declaration)
            self.assertFinding(self.run_case(files={FACADE: source}), expected)

    def test_facade_wrapper_must_delegate_once(self) -> None:
        cases = (
            ("    M_Impl.DP_Open_Impl\n", "    M_Impl.DP_Open_Impl\n    M_Impl.DP_Open_Impl\n"),
            ("    M_Impl.DP_Open_Impl\n", ""),
            ("    M_Impl.DP_Open_Impl\n", "    DP_Open_Impl\n"),
            ("    M_Impl.DP_Open_Impl\n", "    M_Impl.DP_Click_Impl\n"),
            ("    M_Impl.DP_Open_Impl\n", "    M_Fac.DP_Open_Impl\n"),
        )
        for old, new in cases:
            source = FACADE_SOURCE.replace(old, new)
            self.assertFinding(self.run_case(files={FACADE: source}), "DP_Open must delegate in one statement")

    def test_internal_code_never_calls_the_facade(self) -> None:
        source = IMPL_SOURCE.replace("Public Sub DP_Click_Impl()\n", "Public Sub DP_Click_Impl()\n    DP_Open\n")
        self.assertFinding(self.run_case(files={IMPL: source}), "M_Impl.bas: calls the facade wrapper DP_Open")
        form = FORM_SOURCE.replace("Debug.Print DP_LIMIT", "Debug.Print DP_LIMIT\n    M_Fac.DP_Get DP_Mode_A")
        self.assertFinding(self.run_case(files={"src/forms/UF_X.frm": form}), "calls the facade wrapper DP_Get")
        host = ('Attribute VB_Name = "ThisWorkbook"\nOption Explicit\nPrivate Sub Workbook_Open()\n'
                "    DP_Open\nEnd Sub\n")
        manifest = self.changed("DP_Open", channels=["direct-vba", "macro-dialog", "project-internal"])
        self.assertEqual(self.run_case(files={"src/addin/ThisWorkbook.cls": host}, manifest=manifest), [])


if __name__ == "__main__":
    unittest.main()
