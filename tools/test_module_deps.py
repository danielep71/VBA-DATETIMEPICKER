"""Offline fixtures for the module dependency gate (#24)."""
import unittest
from typing import Any

import check_module_deps as deps

FACADE = "src/modules/M_Fac.bas"
FACADE_SOURCE = """Attribute VB_Name = "M_Fac"
Option Explicit
    Public Enum DP_Mode
        DP_Mode_A = 0 'First
        DP_Mode_B = 1 'Second
    End Enum
    Public Type DP_Result
        Count As Long
    End Type
Public Sub DP_Open()
    M_A.M_A_Open
End Sub
"""


def module(name: str, body: str) -> str:
    return f'Attribute VB_Name = "{name}"\r\nOption Explicit\r\nOption Private Module\r\n{body}'


LEAF = module("M_Leaf", """
    Public gDP_Value As Long 'Owned value
    Public Const DP_LIMIT As Long = 5 'Limit
Public Sub M_Leaf_StoreValue(ByVal Value As Long)
    gDP_Value = Value
End Sub
""")


def analyze(**extra: str) -> dict[str, Any]:
    files = {FACADE: FACADE_SOURCE, "src/modules/M_Leaf.bas": LEAF}
    files.update({f"src/modules/{name}.bas": text for name, text in extra.items()
                  if not name.startswith(("UF_", "c"))})
    files.update({f"src/forms/{name}.frm": text for name, text in extra.items() if name.startswith("UF_")})
    files.update({f"src/classes/{name}.cls": text for name, text in extra.items() if name.startswith("c")})
    return deps.analyze(files, FACADE)


class ModuleDependencyTests(unittest.TestCase):
    def test_layered_modules_pass_and_record_edges(self) -> None:
        report = analyze(M_A=module("M_A", """
Public Sub M_A_Open()
    Dim Mode As DP_Mode
    Mode = DP_Mode_B
    M_Leaf_StoreValue DP_LIMIT
    Debug.Print gDP_Value
End Sub
"""))
        self.assertEqual(report["status"], "pass", report["findings"])
        self.assertEqual(report["dependencies"]["M_A"], ["M_Leaf"])
        self.assertNotIn("M_Fac", report["dependencies"])

    def test_cycle_is_reported_with_its_edges(self) -> None:
        report = analyze(
            M_A=module("M_A", "Public Sub M_A_Open()\n    M_B_Run\nEnd Sub\n"),
            M_B=module("M_B", "Public Sub M_B_Run()\n    M_B_Helper\nEnd Sub\n"
                              "Private Sub M_B_Helper()\n    M_A.M_A_Open\nEnd Sub\n"))
        self.assertEqual(report["status"], "fail")
        cycle = [f for f in report["findings"] if f.startswith("Module dependency cycle")]
        self.assertEqual(len(cycle), 1)
        self.assertIn("M_A, M_B", cycle[0])
        self.assertIn("M_B -> M_A (src/modules/M_B.bas:", cycle[0])

    def test_calling_a_facade_procedure_is_reported(self) -> None:
        report = analyze(M_A=module("M_A", "Public Sub M_A_Open()\nEnd Sub\n"
                                           "Private Sub Again()\n    DP_Open\nEnd Sub\n"))
        self.assertEqual(report["status"], "fail")
        self.assertIn("calls the facade procedure DP_Open", report["findings"][0])

    def test_facade_types_enums_and_members_are_allowed(self) -> None:
        report = analyze(M_A=module("M_A", """
Public Function M_A_Open(ByVal Mode As DP_Mode) As DP_Result
    If Mode = DP_Mode_A Then M_A_Open.Count = 1
End Function
"""))
        self.assertEqual(report["status"], "pass", report["findings"])

    def test_foreign_writes_are_reported(self) -> None:
        report = analyze(M_A=module("M_A", """
Public Sub M_A_Open()
    gDP_Value = 1
    If True Then gDP_Value = 2
    M_Leaf.gDP_Value = 3
End Sub
"""))
        writes = [f for f in report["findings"] if "writes gDP_Value" in f]
        self.assertEqual([f.split(":")[1] for f in writes], ["6", "7", "8"])
        self.assertIn("which M_Leaf owns", writes[0])

    def test_reads_comparisons_comments_strings_and_locals_are_not_writes(self) -> None:
        report = analyze(M_A=module("M_A", """
Public Sub M_A_Open()
    Dim Copy As Long
    Copy = gDP_Value
    If gDP_Value = 1 Then Copy = 2
    'gDP_Value = 4
    Debug.Print "gDP_Value = 5"
End Sub
Private Sub Shadow(ByVal gDP_Value As Long)
    gDP_Value = 6
End Sub
"""))
        self.assertEqual(report["status"], "pass", report["findings"])

    def test_a_local_shadows_only_inside_its_own_procedure(self) -> None:
        report = analyze(M_A=module("M_A", """
Public Sub Mutate()
    gDP_Value = 42
End Sub
Private Sub Unrelated(ByVal gDP_Value As Long)
    gDP_Value = 1
End Sub
Private Sub Other()
    Dim DP_LIMIT As Long
    DP_LIMIT = 2
End Sub
Private Function Uses() As Long
    Uses = DP_LIMIT
End Function
"""))
        writes = [f for f in report["findings"] if "writes gDP_Value" in f]
        self.assertEqual([f.split(":")[1] for f in writes], ["6"])
        self.assertEqual(report["dependencies"]["M_A"], ["M_Leaf"])

    def test_a_module_level_private_shadows_the_whole_component(self) -> None:
        report = analyze(M_A=module("M_A", """
    Private gDP_Value As Long 'Own copy
Public Sub Mutate()
    gDP_Value = 42
End Sub
"""))
        self.assertEqual(report["status"], "pass", report["findings"])
        self.assertEqual(report["dependencies"]["M_A"], [])

    def test_a_private_procedure_shadows_a_foreign_public_name(self) -> None:
        report = analyze(
            M_A=module("M_A", "Public Sub M_A_Open()\n    Run\nEnd Sub\n"
                              "Private Sub Run()\nEnd Sub\n"),
            M_B=module("M_B", "Public Sub Run()\n    M_A_Open\nEnd Sub\n"))
        self.assertEqual(report["status"], "pass", report["findings"])
        self.assertEqual(report["dependencies"], {"M_A": [], "M_B": ["M_A"], "M_Leaf": []})

    def test_private_constants_and_enum_members_shadow_foreign_public_names(self) -> None:
        report = analyze(M_A=module("M_A", """
    Private Const DP_LIMIT As Long = 7 'Own limit
    Private Enum DP_Local
        gDP_Value = 1 'Own member
    End Enum
Public Function M_A_Open() As Long
    M_A_Open = DP_LIMIT + gDP_Value
End Function
"""))
        self.assertEqual(report["status"], "pass", report["findings"])
        self.assertEqual(report["dependencies"]["M_A"], [])

    def test_loop_redim_and_erase_writes_are_reported(self) -> None:
        report = analyze(M_A=module("M_A", """
Public Sub M_A_Open()
    For gDP_Value = 1 To 10
    Next gDP_Value
    For Each gDP_Value In Array(1)
    Next gDP_Value
    ReDim gDP_Value(1)
    ReDim Preserve M_Leaf.gDP_Value(2)
    Erase gDP_Value
End Sub
"""))
        writes = [f for f in report["findings"] if "writes gDP_Value" in f]
        self.assertEqual([f.split(":")[1] for f in writes], ["6", "8", "10", "11", "12"])

    def test_implicitly_public_procedures_and_enums_are_indexed(self) -> None:
        report = analyze(
            M_A=module("M_A", "Sub M_A_Open()\n    M_B_Run\nEnd Sub\n"
                              "Enum DP_Kind\n    DP_Kind_One = 1 'One\nEnd Enum\n"),
            M_B=module("M_B", "Sub M_B_Run()\n    M_A_Open\nEnd Sub\n"),
            M_C=module("M_C", "Public Function M_C_Get() As Long\n    M_C_Get = DP_Kind_One\n"
                              "End Function\n"
                              "Private Function M_C_Limit() As Long\n    Const Local As Long = 1\n"
                              "    M_C_Limit = Local\nEnd Function\n"))
        cycle = [f for f in report["findings"] if f.startswith("Module dependency cycle")]
        self.assertEqual(len(cycle), 1)
        self.assertIn("M_A, M_B", cycle[0])
        self.assertEqual(report["dependencies"]["M_C"], ["M_A"])

    def test_an_enum_qualified_member_records_the_dependency(self) -> None:
        report = analyze(
            M_A=module("M_A", "Public Enum A_Mode\n    A_First = 0 'One\nEnd Enum\n"
                              "Public Function M_A_Get() As Long\n    M_A_Get = B_Mode.B_First\n"
                              "End Function\n"),
            M_B=module("M_B", "Public Enum B_Mode\n    B_First = 0 'One\nEnd Enum\n"
                              "Public Function M_B_Get() As Long\n    M_B_Get = A_Mode.A_First\n"
                              "    Debug.Print Application.Name\nEnd Function\n"))
        cycle = [f for f in report["findings"] if f.startswith("Module dependency cycle")]
        self.assertEqual(len(cycle), 1)
        self.assertIn("M_A -> M_B (src/modules/M_A.bas:", cycle[0])
        self.assertEqual(report["dependencies"]["M_B"], ["M_A"])

    def test_type_fields_and_enum_members_are_not_references(self) -> None:
        report = analyze(
            M_A=module("M_A", "Public Type A_Result\n    Run As Long 'Field\n"
                              "    Items(1 To DP_LIMIT) As Long 'Bounded field\nEnd Type\n"
                              "Public Sub M_A_Open()\nEnd Sub\n"),
            M_B=module("M_B", "Public Sub Run()\n    M_A_Open\nEnd Sub\n"))
        self.assertEqual(report["status"], "pass", report["findings"])
        self.assertEqual(report["dependencies"]["M_A"], ["M_Leaf"])
        self.assertEqual(report["dependencies"]["M_B"], ["M_A"])

    def test_every_owner_of_a_duplicated_variable_is_checked(self) -> None:
        report = analyze(
            M_A=module("M_A", "    Public gDP_Twin As Long 'A copy\n"),
            M_B=module("M_B", "    Public gDP_Twin As Long 'B copy\n"),
            M_C=module("M_C", "Public Sub M_C_Run()\n    M_A.gDP_Twin = 42\n    gDP_Twin = 43\nEnd Sub\n"))
        writes = sorted(f.split(": ", 1)[1] for f in report["findings"] if "writes gDP_Twin" in f)
        self.assertEqual(len(writes), 3)
        self.assertEqual(sum("which M_A owns" in f for f in writes), 2)
        self.assertEqual(sum("which M_B owns" in f for f in writes), 1)
        own = analyze(M_A=module("M_A", "    Public gDP_Twin As Long 'A copy\n"
                                        "Public Sub M_A_Set()\n    M_A.gDP_Twin = 1\nEnd Sub\n"),
                      M_B=module("M_B", "    Public gDP_Twin As Long 'B copy\n"))
        self.assertEqual(own["status"], "pass", own["findings"])

    def test_continued_declarations_are_one_statement(self) -> None:
        report = analyze(
            M_A=module("M_A", "    Public gDP_First As Long, _\n        gDP_Other As Long 'Pair\n"),
            M_B=module("M_B", "Public Sub M_B_Run()\n    M_A.gDP_Other = 42\nEnd Sub\n"))
        self.assertEqual(report["dependencies"]["M_B"], ["M_A"])
        self.assertEqual(len(report["findings"]), 1, report["findings"])
        self.assertIn("src/modules/M_B.bas:5: M_B writes gDP_Other, which M_A owns",
                      report["findings"][0])

    def test_named_argument_labels_are_not_references(self) -> None:
        report = analyze(
            M_A=module("M_A", "Public Sub M_A_Open()\n    LocalHelper Run:=1\nEnd Sub\n"
                              "Private Sub LocalHelper(ByVal Run As Long)\nEnd Sub\n"),
            M_B=module("M_B", "Public Sub Run()\n    M_A_Open\nEnd Sub\n"))
        self.assertEqual(report["status"], "pass", report["findings"])
        self.assertEqual(report["dependencies"]["M_A"], [])

    def test_forms_and_classes_are_checked_for_writes_but_not_graphed(self) -> None:
        form = ('VERSION 5.00\r\nBegin {C62A69F0} UF_X\r\nEnd\r\nAttribute VB_Name = "UF_X"\r\n'
                "Option Explicit\r\nPrivate Sub UserForm_Click()\r\n    gDP_Value = 1\r\n"
                "    M_Leaf_StoreValue 2\r\nEnd Sub\r\n")
        report = analyze(UF_X=form, M_A=module("M_A", "Public Sub M_A_Open()\n    UF_X.Show\nEnd Sub\n"))
        self.assertEqual(report["status"], "fail")
        self.assertEqual(len(report["findings"]), 1)
        self.assertIn("src/forms/UF_X.frm:7: UF_X writes gDP_Value", report["findings"][0])
        self.assertNotIn("UF_X", report["dependencies"])

    def test_owner_may_write_its_own_variable(self) -> None:
        self.assertEqual(analyze()["status"], "pass")

    def test_cycles_finds_only_multi_module_components(self) -> None:
        self.assertEqual(deps.cycles({"a": {"b"}, "b": {"c"}, "c": {"a"}, "d": {"a"}}), [["a", "b", "c"]])
        self.assertEqual(deps.cycles({"a": {"b"}, "b": set()}), [])


if __name__ == "__main__":
    unittest.main()
