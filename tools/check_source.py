#!/usr/bin/env python3
"""Check DateTimePicker exports and Ribbon references without running Office."""
from __future__ import annotations

import re
import sys
from collections.abc import Callable
from pathlib import Path
from typing import Any
from xml.parsers import expat

from _gatelib import parse_report_args, run_gate, tracked_files
from check_vba_conditionals import strip_vba

REQUIRED = {
    "src/modules/M_DatePicker.bas", "src/modules/M_DP_Core.bas",
    "src/modules/M_DP_Shared.bas",
    "src/modules/M_DP_Captions.bas", "src/modules/M_DP_DatePolicy.bas",
    "src/modules/M_DP_MacroNames.bas", "src/modules/M_DP_Window.bas",
    "src/modules/M_DP_Timer.bas", "src/modules/M_DP_ContextMenu.bas",
    "src/modules/M_DP_Keyboard.bas", "src/modules/M_DP_GridIcon.bas",
    "src/modules/M_DP_GridIconAsset.bas", "src/modules/M_DP_Settings.bas",
    "src/modules/M_DP_SettingsApply.bas",
    "src/modules/M_DP_WriteBack.bas",
    "src/modules/M_DP_Registry.bas", "src/modules/M_DP_Lease.bas",
    "src/modules/M_DP_Runtime.bas",
    "src/modules/M_DP_Picker.bas",
    "src/modules/M_DP_FormBridge.bas",
    "src/modules/M_DP_ModalPick.bas",
    "src/modules/M_DP_DateGrid.bas",
    "src/modules/M_DP_FormKeys.bas",
    "src/modules/M_DP_FormLayout.bas",
    "src/modules/M_DP_SettingsPanel.bas",
    "src/classes/cDatePickerManager.cls",
    "src/classes/cDatePickerLabelHook.cls", "src/classes/cDatePickerKeyHook.cls",
    "src/forms/UF_DatePicker.frm", "src/forms/UF_DatePicker.frx", "src/ribbon/customUI.xml",
    "test/M_cDP_Test.bas", "test/M_cDP_TestSupport.bas",
    "test/M_cDP_TestSettings.bas", "test/M_cDP_TestUI.bas",
    "test/M_cDP_TestWriteBack.bas", "test/M_cDP_TestRuntime.bas",
    "test/M_cDP_TestIntegrations.bas", "test/M_cDP_TestWindow.bas",
    "test/M_cDP_TestCoexistence.bas",
    "test/M_cDP_TestModalPick.bas",
    "demo/M_DEMO_BUILDER.bas", "demo/M_DEMO_FASTMODE.bas", "demo/M_DEMO_FORMAT.bas",
    "demo/M_DEMO_TABLE.bas", "demo/M_DEMO_BUTTONS.bas", "demo/M_DP_DEMO.bas",
    "demo/test/M_DEMO_TEST.bas",
}


def ribbon_callback_attributes(data: bytes) -> list[tuple[str, str, str]]:
    """Parse bounded XML with DTDs forbidden; return (element, attribute, callback) triples."""
    if len(data) > 1_000_000:
        raise ValueError("Ribbon XML exceeds 1 MB")
    parser = expat.ParserCreate()
    callbacks: list[tuple[str, str, str]] = []

    def reject_dtd(*args: object) -> None:
        raise ValueError("Ribbon DTD declarations are forbidden")

    def element(name: str, attributes: dict[str, str]) -> None:
        for key, value in attributes.items():
            if key.startswith("on") or key.startswith("get") or key == "loadImage":
                callbacks.append((name, key, value))

    parser.StartDoctypeDeclHandler = reject_dtd
    parser.StartElementHandler = element
    parser.Parse(data, True)
    return callbacks


def ribbon_callbacks(data: bytes) -> list[str]:
    """Callback names referenced by Ribbon XML, in document order."""
    return [value for _element, _attribute, value in ribbon_callback_attributes(data)]


DEMO_FAST_MODE = "demo/M_DEMO_FASTMODE.bas"
FAST_MODE_SETTING = re.compile(
    r"^\s*(?:Excel\.)?Application\.(?:ScreenUpdating|EnableEvents|DisplayAlerts|Calculation)\s*=", re.I)


def is_demo_builder(path: str) -> bool:
    """True for a demo builder module: demo/M_DEMO_*.bas, not the demo tests (#62)."""
    return re.fullmatch(r"demo/M_DEMO_\w+\.bas", path) is not None


def unconsumed_builder_publics(builder: str, others: list[str]) -> list[str]:
    """Public declarations of the demo builder that no other VBA component uses (#93)."""
    declared = re.findall(r"^\s*Public\s+(?:Sub|Function|Const|Type|Enum)\s+(\w+)",
                          builder, re.M | re.I)
    code = "\n".join(strip_vba(line) for text in others for line in text.splitlines())
    return [name for name in declared
            if not re.search(r"(?<![\w.])" + re.escape(name) + r"(?!\w)", code, re.I)]


def demo_builder_findings(texts: dict[str, str]) -> list[str]:
    """Layout rules for the demo builder modules (#62).

    Every builder module is Option Private Module, each of its Public
    declarations has a consumer in another component, and only the fast-mode
    module switches the application settings the #52 transaction owns."""
    findings = []
    for path, text in texts.items():
        if is_demo_builder(path):
            if not re.search(r"^Option\s+Private\s+Module\b", text, re.M | re.I):
                findings.append(f"{path}: a demo builder module must be Option Private Module")
            for name in unconsumed_builder_publics(text, [t for p, t in texts.items() if p != path]):
                findings.append(f"{path}: Public {name} has no consumer outside the "
                                "module; make it Private or remove it")
        if path.startswith("demo/") and not path.startswith("demo/test/") and path != DEMO_FAST_MODE:
            for number, line in enumerate(text.splitlines(), 1):
                if FAST_MODE_SETTING.match(code_without_strings(line)):
                    findings.append(f"{path}:{number}: application settings change outside "
                                    f"{DEMO_FAST_MODE}; use DEMO_FastMode_Begin/End")
    return findings


def code_without_strings(line: str) -> str:
    """One VBA line without its comment and with every string literal emptied."""
    return re.sub(r'"(?:[^"]|"")*"', '""', strip_vba(line))


def demo_references_in_production(production: dict[str, str], demo: dict[str, str]) -> list[str]:
    """Names owned by demo/ that production source uses as code (#86).

    Production reaches the demo package only by name, inside string literals,
    so a demo module name or public declaration in production code is a
    compile-time dependency on demo/."""
    owned: dict[str, str] = {}
    for path, text in demo.items():
        owned[Path(path).stem.casefold()] = Path(path).stem
        for name in re.findall(r"^\s*Public\s+(?:Sub|Function|Const|Type|Enum|Property\s+(?:Get|Let|Set))"
                               r"\s+(\w+)", text, re.M | re.I):
            owned[name.casefold()] = name
    findings = []
    for path, text in sorted(production.items()):
        words = {word.casefold() for line in text.splitlines()
                 for word in re.findall(r"(?<![\w.])\w+", code_without_strings(line))}
        for key in sorted(words & owned.keys()):
            findings.append(f"{path}: production source names {owned[key]}, which demo/ owns; "
                            "reach the demo package only by name (#86)")
    return findings


HARNESS_RUNNER = "test/M_cDP_Test.bas"
HARNESS_SUPPORT = "test/M_cDP_TestSupport.bas"
RUNNER_MACROS = {"TST_DP_RunAll", "TST_DP_RunAll_WithUISmoke", "TST_DP_ReportEnvironment"}


def option_private(text: str) -> bool:
    return any(re.fullmatch(r"\s*Option Private Module\s*", strip_vba(line), re.I)
               for line in text.splitlines())


def harness_layout_findings(texts: dict[str, str]) -> list[str]:
    """Keep the split regression harness to its contract (#61).

    Only the runner module may be listed by Alt+F8: every other harness module
    is Option Private Module, and the runner's argument-free Public Subs are
    the intended macros. Every suite the registry lists must have a dispatch
    case in TST_DP_RunSuiteSafe, and every dispatch case a registration."""
    findings = []
    harness = {p: t for p, t in texts.items() if p.startswith("test/") and p.endswith(".bas")}
    for path, text in sorted(harness.items()):
        if path != HARNESS_RUNNER and not option_private(text):
            findings.append(f"{path}: harness modules other than {HARNESS_RUNNER} must be "
                            "Option Private Module")
    for path in sorted(p for p in texts if p.startswith(("test/", "demo/test/"))):
        if option_private(texts[path]):
            continue
        macros = set(re.findall(r"^\s*Public\s+Sub\s+(\w+)\s*\(\s*\)", texts[path], re.M | re.I))
        allowed = RUNNER_MACROS if path == HARNESS_RUNNER else set()
        for name in sorted(macros - allowed):
            findings.append(f"{path}: Public Sub {name} would be listed by Alt+F8; give it an argument, "
                            "make it Private, or move it to an Option Private Module module")
    support = texts.get(HARNESS_SUPPORT, "")
    registered = re.findall(r'^\s*TST_DP_RegisterSuite Registry, "(\w+)", TST_DP_SUITE_\w+\s*$',
                            support, re.M)
    runner = re.search(r"^\s*(?:Public|Private)\s+Sub\s+TST_DP_RunSuiteSafe\b(.*?)^End Sub",
                       support, re.M | re.S)
    cases = set()
    for line in (runner.group(1) if runner else "").splitlines():
        if re.match(r"\s*Case\s+\"", line):
            cases.update(re.findall(r'"(\w+)"', line))
    if HARNESS_SUPPORT in texts:
        if not registered:
            findings.append(f"{HARNESS_SUPPORT}: no TST_DP_RegisterSuite registration found")
        upper = {name.upper() for name in registered}
        for name in sorted(set(registered)):
            if name.upper() not in cases:
                findings.append(f"{HARNESS_SUPPORT}: registered suite {name} has no TST_DP_RunSuiteSafe case")
        for case in sorted(cases - upper):
            findings.append(f"{HARNESS_SUPPORT}: TST_DP_RunSuiteSafe case {case} is not registered")
    return findings


LABEL_HOOK = "src/classes/cDatePickerLabelHook.cls"
KEY_HOOK = "src/classes/cDatePickerKeyHook.cls"
LABEL_FORM = "src/forms/UF_DatePicker.frm"
LABEL_BRIDGE = "src/modules/M_DP_FormBridge.bas"


def vba_procedure(text: str, kind: str, name: str) -> str | None:
    """Body of one procedure, from its signature to its End line, or None."""
    found = re.search(rf"^[ \t]*(?:Public|Private|Friend)?[ \t]*{kind}[ \t]+{re.escape(name)}\b"
                      rf".*?^End[ \t]+{kind}\b", text, re.M | re.S | re.I)
    return found.group(0) if found else None


def vba_string_const(text: str, name: str) -> str | None:
    found = re.search(rf"^\s*(?:Private\s+|Public\s+)?Const\s+{re.escape(name)}\s+As\s+String"
                      rf'\s*=\s*"([^"]*)"', text, re.M | re.I)
    return found.group(1) if found else None


def direct_case_labels(body: str) -> set[str]:
    """String labels of the Case lines (with continuations) of a procedure."""
    labels: set[str] = set()
    lines = [strip_vba(line) for line in body.splitlines()]
    index = 0
    while index < len(lines):
        if re.match(r"\s*Case\s+\"", lines[index]):
            statement = lines[index]
            while statement.rstrip().endswith("_") and index + 1 < len(lines):
                index += 1
                statement = statement.rstrip()[:-1] + " " + lines[index]
            labels.update(re.findall(r'"(\w+)"', statement))
        index += 1
    return labels


def public_sub_parameters(text: str, name: str) -> list[str] | None:
    """Parameter list of a Public Sub as written, or None when it is not declared."""
    found = re.search(rf"^\s*Public\s+Sub\s+{re.escape(name)}\s*\(([^)]*)\)", text, re.M | re.I)
    return None if not found else [p.strip() for p in found.group(1).split(",") if p.strip()]


def label_hook_binding_findings(texts: dict[str, str]) -> list[str]:
    """Keep the label hook bindings and their registry to one contract (#28).

    cDatePickerLabelHook checks a click binding against the registry in
    M_DP_FormBridge, so the registry must list exactly the actions the form's
    router handles. The hover and drag members the hook calls late-bound must
    be public on UF_DatePicker, every literal action a form hook is bound to
    must be registered, and every hook the form creates must be stored in a
    hook collection so its events stay alive."""
    if not all(p in texts for p in (LABEL_HOOK, LABEL_FORM, LABEL_BRIDGE)):
        return []
    hook, form, bridge = texts[LABEL_HOOK], texts[LABEL_FORM], texts[LABEL_BRIDGE]
    findings = []
    handler = vba_string_const(bridge, "DP_LABEL_CLICK_HANDLER")
    registry = vba_procedure(bridge, "Function", "M_FormBridge_IsKnownLabelAction")
    if not handler or registry is None:
        return [f"{LABEL_BRIDGE}: the label action registry (#28) is missing"]
    router = vba_procedure(form, "Sub", handler)
    if router is None or public_sub_parameters(form, handler) != ["ByVal ActionName As String"]:
        return [f"{LABEL_FORM}: the registered click handler {handler} must be "
                "Public Sub (ByVal ActionName As String)"]
    default = re.search(r'Optional\s+ByVal\s+ClickHandlerName\s+As\s+String\s*=\s*"(\w+)"', hook)
    if not default or default.group(1) != handler:
        findings.append(f"{LABEL_HOOK}: the default ClickHandlerName must be {handler}")
    registered, routed = direct_case_labels(registry), direct_case_labels(router)
    for name in sorted(routed - registered):
        findings.append(f"{LABEL_BRIDGE}: the router handles {name}, which the registry does not list")
    for name in sorted(registered - routed):
        findings.append(f"{LABEL_BRIDGE}: the registry lists {name}, which the router does not handle")
    for bridge_const, form_const in (("DP_LABEL_ACTION_DAY", "DAY_PICKED_PREFIX"),
                                     ("DP_LABEL_ACTION_PICKER", "PICKER_ITEM_PREFIX")):
        if vba_string_const(bridge, bridge_const) != vba_string_const(router, form_const):
            findings.append(f"{LABEL_BRIDGE}: {bridge_const} differs from the router's {form_const}")
    for member in sorted(set(re.findall(r"RoutedOwnerForm\.(\w+)\s+RoutedLabelName", hook))):
        parameters = public_sub_parameters(form, member)
        if parameters is None or len(parameters) != 1 or not re.fullmatch(
                r"ByVal\s+\w+\s+As\s+String", parameters[0], re.I):
            findings.append(f"{LABEL_FORM}: the hover member {member} must be "
                            "Public Sub (ByVal LabelName As String)")
    drag = vba_string_const(hook, "DRAG_MEMBER")
    if not drag or public_sub_parameters(form, drag) != []:
        findings.append(f"{LABEL_FORM}: the drag member {drag or '(missing)'} must be a Public Sub "
                        "without parameters")
    allowed = set(registered)
    for number, call in hook_initialize_calls(form):
        action = re.search(r'ActionName:=\s*"(\w*)"', call) or re.match(
            r'\s*\w+\.Initialize\s+[^,]+,[^,]+,\s*"(\w*)"', call)
        if action and action.group(1) and action.group(1).upper() not in allowed:
            findings.append(f"{LABEL_FORM}:{number}: hook action {action.group(1)} is not in the registry")
    findings.extend(unstored_hook_findings(form))
    return findings


def key_hook_binding_findings(texts: dict[str, str]) -> list[str]:
    """The form must declare the member the key hook calls late-bound (#29)."""
    if not all(p in texts for p in (KEY_HOOK, LABEL_FORM)):
        return []
    calls = re.findall(r"RoutedOwnerForm\.(\w+)\(([^)]*)\)", "\n".join(
        strip_vba(line) for line in texts[KEY_HOOK].splitlines()))
    if not calls:
        return [f"{KEY_HOOK}: no call to the owner form was found"]
    findings = []
    for member, arguments in calls:
        declared = re.search(rf"^Public\s+Function\s+{re.escape(member)}\s*\((.*?)\)\s+As\s+Boolean\b",
                             texts[LABEL_FORM].replace("\r\n", "\n"), re.M | re.S | re.I)
        if not declared or declared.group(1).count(",") != arguments.count(","):
            findings.append(f"{LABEL_FORM}: the key member {member} must be a Public Function "
                            f"As Boolean with {arguments.count(',') + 1} parameters")
    return findings


def hook_initialize_calls(form: str) -> list[tuple[int, str]]:
    """Each LabelHook.Initialize statement of the form, joined over continuations."""
    calls = []
    lines = [strip_vba(line) for line in form.splitlines()]
    for index, line in enumerate(lines):
        if re.match(r"\s*LabelHook\.Initialize\b", line):
            statement, cursor = line, index
            while statement.rstrip().endswith("_") and cursor + 1 < len(lines):
                cursor += 1
                statement = statement.rstrip()[:-1] + " " + lines[cursor]
            calls.append((index + 1, statement))
    return calls


def unstored_hook_findings(form: str) -> list[str]:
    """Hooks the form initializes without storing them in a hook collection."""
    findings = []
    pending: int | None = None
    for number, raw in enumerate(form.splitlines(), 1):
        line = strip_vba(raw)
        if re.match(r"\s*LabelHook\.Initialize\b", line) or re.match(r"\s*End\s+(Sub|Function)\b", line):
            if pending is not None:
                findings.append(f"{LABEL_FORM}:{pending}: label hook is not added to a hook "
                                "collection before the next hook or the end of the procedure")
            pending = number if "Initialize" in line else None
        elif re.match(r"\s*m\w+Hooks\.Add\s+LabelHook\b", line):
            pending = None
    return findings


def form_resource_findings(path: str, text: str, tracked: set[str],
                           size_of: Callable[[str], int]) -> list[str]:
    """A UserForm export must reference a tracked .frx beside it, at offsets inside it."""
    findings = []
    companions = re.findall(r'"([^"\r\n]+\.frx)":([0-9A-Fa-f]+)', text)
    if not companions:
        findings.append(f"{path}: no form resource reference")
    for filename, offset in companions:
        companion = (Path(path).parent / filename).as_posix()
        if Path(filename).name != filename or companion not in tracked:
            findings.append(f"{path}: missing or unsafe form resource {filename}")
        elif size_of(companion) <= int(offset, 16):
            findings.append(f"{path}: resource offset is outside {filename}")
    return findings


ANALYTICS_ENVIRONMENT = "analytics"
ANALYTICS_ALLOWED = {(".github/workflows/daily-traffic.yml", "traffic")}


QUOTED_KEY = re.compile(r"""^(\s*)(["'])([^"']*)\2(\s*:)""")
YAML_ESCAPE = re.compile(r"\\(?:x([0-9A-Fa-f]{2})|u([0-9A-Fa-f]{4})|U([0-9A-Fa-f]{8}))")
SEQUENCE_ITEM = re.compile(r"\s*-(?:\s|$)")
PLAIN_KEY = re.compile(r"\s*(?:[\w.-]+|<<):(?:\s|$)")
ENVIRONMENT_NAME = re.compile(r"[A-Za-z0-9_.-]+")
QUOTED_SCALAR = re.compile(r"'[^']*'" + r'|"(?:[^"\\]|\\.)*"')
KEY_SPACE = re.compile(r"^(\s*[\w.-]+)\s+:(?=\s|$)")
YAML_BLOCK_START = re.compile(r"(?:^\s*-|:)\s+[|>][-+1-9]*$")
YAML_NODE_REF = re.compile(r"(?:^\s*(?:-\s+)?|:\s+)[&*][\w.-]|^\s*(?:-\s+)?<<\s*:")


def yaml_unescape(line: str) -> str:
    """Decode YAML \\x, \\u and \\U escapes so escaped keys and values read as plain text."""
    return YAML_ESCAPE.sub(lambda m: chr(int(m.group(1) or m.group(2) or m.group(3), 16)), line)


def workflow_environment_findings(workflows: dict[str, str]) -> list[str]:
    """Only the traffic export job may request the analytics environment (#15).

    GitHub environments are repository-level, so the analytics key reaches any job
    that names the environment. A structured pass reads job-level environment keys
    (quoted keys included) and rejects every other job, an environment computed
    from an expression, and forms it cannot read. Shapes it cannot inspect fail
    closed: inline content on the jobs: line or on a job line (flow-style jobs),
    YAML anchors, aliases or merge keys inside jobs, and an environment whose
    value is not on the same line as environment: or name:. Block-scalar
    contents (run: | scripts) are text, not keys, and are skipped. A backstop
    then rejects any other non-comment mention of analytics, so spellings the
    line reader does not model (escapes, keys outside jobs) cannot pass."""
    findings: list[str] = []
    for path, text in sorted(workflows.items()):
        findings.extend(workflow_file_findings(path, text))
    return findings


def workflow_file_findings(path: str, text: str) -> list[str]:
    """Analytics-boundary findings for one workflow file."""
    findings: list[str] = []
    accepted: set[int] = set()
    flagged: set[int] = set()
    state: dict[str, Any] = {"job": None, "pending": None, "value_at": None}

    def reject(number: int, message: str) -> None:
        findings.append(f"{path}:{number}: {message}")
        flagged.add(number)

    def close_pending() -> None:
        if state["pending"] is not None:
            reject(state["pending"], f"job {state['job']} declares an environment mapping "
                   "without a name; name the environment so the analytics boundary can be checked")
            state["pending"] = None

    in_jobs, job_indent, key_indent, block = False, None, None, None
    lines = [KEY_SPACE.sub(r"\1:", QUOTED_KEY.sub(r"\1\3\4", yaml_unescape(
        re.sub(r"\s+#.*$", "", raw).rstrip()))) for raw in text.splitlines()]
    first_line = next((number for number, line in enumerate(lines, 1)
                       if line.strip() and not line.lstrip().startswith("#")), 0)
    for number, line in enumerate(lines, 1):
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        indent = len(line) - len(line.lstrip())
        if block is not None and indent > block:
            continue
        if number == first_line and indent > 0:
            reject(number, "indents its top-level keys; start them in the first column so the "
                   "analytics boundary can be checked")
        block = indent if YAML_BLOCK_START.search(line) else None
        structural = indent == 0 or (in_jobs and (
            indent == (job_indent if job_indent is not None else indent)
            or indent == (key_indent if key_indent is not None else indent)))
        if (structural and not PLAIN_KEY.match(line) and not SEQUENCE_ITEM.match(line)
                and line.strip() not in ("---", "...")):
            reject(number, "uses a key form this check cannot inspect; write plain key: lines "
                   "at the top level and in jobs")
            continue
        if indent == 0:
            close_pending()
            in_jobs, job_indent, key_indent = line.startswith("jobs:"), None, None
            state["job"] = None
            if in_jobs and line[len("jobs:"):].strip():
                reject(number, "declares jobs inline; write jobs: as a block mapping so the "
                       "analytics boundary can be checked")
            continue
        if not in_jobs:
            continue
        value_at, state["value_at"] = state["value_at"], None
        if value_at is not None and indent > value_at[1]:
            reject(number, f"job {state['job']} continues its environment on a line this check "
                   "cannot read; write environment: <name> or name: <name> on one line")
            flagged.add(value_at[0])
            continue
        if YAML_NODE_REF.search(QUOTED_SCALAR.sub('""', line)):
            reject(number, "uses a YAML anchor, alias or merge key inside jobs; write job keys "
                   "out so the analytics boundary can be checked")
        if job_indent is None:
            job_indent = indent
        if indent == job_indent:
            close_pending()
            state["job"], _, inline = line.strip().partition(":")
            key_indent = None
            if inline.strip() and number not in flagged:
                reject(number, f"job {state['job']} is declared in a form this check cannot "
                       "inspect; write each job as a block mapping")
            continue
        if key_indent is None:
            key_indent = indent
        if number in flagged:
            continue
        value, declared = None, state["pending"]
        if declared is not None:
            named = re.match(r"\s*name\s*:\s*(.*)$", line)
            if indent <= key_indent:
                close_pending()
                declared = None
            elif named and named.group(1):
                value, state["pending"] = named.group(1), None
            elif named or not re.match(r"\s*[\w.-]+\s*:", line):
                reject(number, f"job {state['job']} continues its environment on a line this "
                       "check cannot read; write environment: <name> or name: <name> on one line")
                flagged.add(declared)
                state["pending"] = None
                continue
        found = re.match(r"\s*environment\s*:\s*(.*)$", line)
        if value is None and found and indent == key_indent:
            if found.group(1):
                value, declared = found.group(1), number
            else:
                state["pending"] = number
        if value is not None and declared is not None:
            found_findings = environment_value_findings(path, declared, state["job"], value)
            findings.extend(found_findings)
            state["value_at"] = None if found_findings else (declared, indent)
            if found_findings:
                flagged.update({declared, number})
            elif (path, state["job"]) in ANALYTICS_ALLOWED:
                accepted.add(number)
    close_pending()
    for number, line in enumerate(lines, 1):
        if (number not in accepted | flagged and not line.lstrip().startswith("#")
                and ANALYTICS_ENVIRONMENT in line.casefold()):
            findings.append(f"{path}:{number}: names analytics outside the traffic export's "
                            "environment declaration (#15)")
    return findings


def environment_value_findings(path: str, number: int, job: str | None, value: str) -> list[str]:
    """Findings for one environment value: only a plain or simply quoted name is readable."""
    name = value.strip()
    if len(name) >= 2 and name[0] == name[-1] and name[0] in ("'", '"'):
        name = name[1:-1]
    if "${{" in name:
        return [f"{path}:{number}: job {job} computes its environment from an expression; "
                "name it literally so the analytics boundary can be checked"]
    if not ENVIRONMENT_NAME.fullmatch(name):
        return [f"{path}:{number}: job {job} declares its environment in a form this check cannot "
                "read; use environment: <name> or a block mapping with name: <name>"]
    if name.casefold() == ANALYTICS_ENVIRONMENT and (path, job) not in ANALYTICS_ALLOWED:
        return [f"{path}:{number}: job {job} requests the analytics environment; only the traffic "
                "export job in .github/workflows/daily-traffic.yml may (#15)"]
    return []


YamlNode = dict[str, Any] | list[Any] | str
BLOCK_INDICATOR = re.compile(r"[|>][-+1-9]*")
STEP_KEY = re.compile(r"^([\w.-]+):(?:\s+(.*))?$")
ERREXIT_OFF = re.compile(r"\bset\b[^;&|\n]*?\s\+(?:[A-Za-z]*e[A-Za-z]*\b|o\s+(?:errexit|pipefail)\b)")
PIPEFAIL_ON = re.compile(r"set\s+(?:-[A-Za-z]+\s+)*-[A-Za-z]*o\s+pipefail")
SHELL_TOKEN = re.compile(r"\|\||&&|[;&|()]|[^;&|()]+")
BLOCK_OPENERS = {"if", "while", "until", "for", "case", "select", "{"}
BLOCK_CLOSERS = {"fi", "done", "esac", "}"}
DIAGNOSTIC_COMMANDS = {"head", "tail", "cat", "echo", "printf"}
LIST_START = re.compile(r";|\b(?:then|do|else)\b|[{(]")


def workflow_lines(text: str) -> list[tuple[int, int, str]]:
    """Non-blank, non-comment lines as (line number, indent, text without the indent)."""
    lines = []
    for number, raw in enumerate(text.splitlines(), 1):
        stripped = raw.strip()
        if stripped and not stripped.startswith("#"):
            lines.append((number, len(raw) - len(raw.lstrip()), raw.rstrip().lstrip()))
    return lines


def parse_workflow_block(lines: list[tuple[int, int, str]], start: int, indent: int,
                         errors: list[tuple[int, str]]) -> tuple[YamlNode, int]:
    """Parse the plain block mappings and sequences of a workflow from lines[start] at indent.

    Mappings become {key: (line, node)}, sequences [(line, node)], and scalars
    their text; a block scalar or a continued plain scalar is joined with
    newlines. Lines in any other form are reported in errors."""
    if start < len(lines) and lines[start][2].startswith("-") and SEQUENCE_ITEM.match(lines[start][2]):
        items: list[Any] = []
        index = start
        while index < len(lines) and lines[index][1] == indent and SEQUENCE_ITEM.match(lines[index][2]):
            number, _, content = lines[index]
            rest = content[1:].lstrip()
            if not rest:
                if index + 1 < len(lines) and lines[index + 1][1] > indent:
                    node, index = parse_workflow_block(lines, index + 1, lines[index + 1][1], errors)
                else:
                    node, index = "", index + 1
            elif not PLAIN_KEY.match(KEY_SPACE.sub(r"\1:", QUOTED_KEY.sub(r"\1\3\4", yaml_unescape(rest)))):
                parts = [rest]
                index += 1
                while index < len(lines) and lines[index][1] > indent:
                    parts.append(lines[index][2])
                    index += 1
                node = "\n".join(parts)
            else:
                inner = indent + len(content) - len(rest)
                lines[index] = (number, inner, rest)
                node, index = parse_workflow_block(lines, index, inner, errors)
            items.append((number, node))
        return items, index
    mapping: dict[str, Any] = {}
    index = start
    while index < len(lines) and lines[index][1] == indent:
        number, _, content = lines[index]
        content = KEY_SPACE.sub(r"\1:", QUOTED_KEY.sub(r"\1\3\4", yaml_unescape(content)))
        found = STEP_KEY.match(re.sub(r"\s+#.*$", "", content))
        if not found or SEQUENCE_ITEM.match(content):
            errors.append((number, "uses a form the failure-policy check cannot read; "
                           "write plain key: lines"))
            index += 1
            while index < len(lines) and lines[index][1] > indent:
                index += 1
            continue
        key, value = found.group(1), (found.group(2) or "").strip()
        index += 1
        if value:
            parts = [] if BLOCK_INDICATOR.fullmatch(value) else [value]
            while index < len(lines) and lines[index][1] > indent:
                parts.append(lines[index][2])
                index += 1
            mapping[key] = (number, "\n".join(parts))
        elif index < len(lines) and (lines[index][1] > indent or (
                lines[index][1] == indent and SEQUENCE_ITEM.match(lines[index][2]))):
            node, index = parse_workflow_block(lines, index, lines[index][1], errors)
            mapping[key] = (number, node)
        else:
            mapping[key] = (number, "")
    return mapping, index


def workflow_root(text: str, errors: list[tuple[int, str]]) -> YamlNode:
    """The top-level node of a workflow, with lines the reader cannot parse in errors."""
    lines = workflow_lines(text)
    root, _ = parse_workflow_block(lines, 0, lines[0][1] if lines else 0, errors)
    return root


def yaml_get(node: Any, *keys: str) -> Any:
    """The node at a path of mapping keys, or None."""
    for key in keys:
        if not isinstance(node, dict) or key not in node:
            return None
        node = node[key][1]
    return node


def yaml_scalar(node: Any) -> str:
    """A scalar node as text without simple surrounding quotes; '' for anything else."""
    if not isinstance(node, str):
        return ""
    text = node.strip()
    if len(text) >= 2 and text[0] == text[-1] and text[0] in ("'", '"'):
        text = text[1:-1]
    return text


def yaml_text(node: Any) -> str:
    """Every scalar under a node, joined, so later steps can be searched for references."""
    if isinstance(node, dict):
        return "\n".join(key + ": " + yaml_text(value) for key, (_, value) in node.items())
    if isinstance(node, list):
        return "\n".join(yaml_text(value) for _, value in node)
    return node or ""


def shell_code(line: str) -> str:
    """One shell line with single-quoted strings blanked and its comment removed.

    The scan tracks quotes, so a # inside a quoted string does not start a comment."""
    out: list[str] = []
    quote = ""
    index = 0
    while index < len(line):
        char = line[index]
        if char == "\\" and quote != "'" and index + 1 < len(line):
            out.append(line[index:index + 2])
            index += 2
            continue
        if quote:
            if char == quote:
                quote = ""
            if quote != "'":
                out.append(char)
        elif char in ("'", '"'):
            quote = char
            out.append(char)
        elif char == "#" and (index == 0 or line[index - 1] in " \t;|&"):
            break
        else:
            out.append(char)
        index += 1
    return "".join(out)


def substitution_end(line: str, start: int) -> int:
    """Index just past the $( ) or backtick substitution that starts at line[start]."""
    if line[start] == "`":
        end = line.find("`", start + 1)
        return len(line) if end < 0 else end + 1
    depth = 0
    for index in range(start + 1, len(line)):
        depth += (line[index] == "(") - (line[index] == ")")
        if depth == 0:
            return index + 1
    return len(line)


def executable_text(line: str) -> str:
    """A line with the literal text of its double-quoted strings blanked.

    The $( ) and backtick substitutions inside a quoted string still run, so
    they are kept (and read the same way) instead of being blanked."""
    out: list[str] = []
    quoted = False
    index = 0
    while index < len(line):
        char = line[index]
        if char == "\\" and index + 1 < len(line):
            out.append("" if quoted else line[index:index + 2])
            index += 2
        elif char == '"':
            quoted = not quoted
            out.append(char)
            index += 1
        elif quoted and (line.startswith("$(", index) or char == "`"):
            end = substitution_end(line, index)
            body = line[index + (1 if char == "`" else 2):end - 1]
            out.append("$(" + executable_text(body) + ")")
            index = end
        else:
            out.append("" if quoted else char)
            index += 1
    return "".join(out)


def open_group_depth(line: str) -> int:
    """How many braces or parentheses the last || { or || ( fallback leaves open."""
    openers = list(re.finditer(r"\|\|\s*[{(]", line))
    if not openers:
        return 0
    text = executable_text(line[openers[-1].start():])
    return text.count("{") + text.count("(") - text.count("}") - text.count(")")


def shell_script_lines(script: str) -> list[str]:
    """Script lines as bash reads them, with comments, single-quoted strings and ${{ }}
    expressions blanked so only shell operators remain.

    A line is joined with the next one after a backslash continuation, after a
    trailing ||, && or |, and while a || { or || ( fallback group is still open."""
    joined = re.sub(r"\\\n", " ", script)
    lines: list[str] = []
    for line in joined.splitlines():
        line = shell_code(re.sub(r"\$\{\{.*?\}\}", "EXPR", line))
        if lines and re.search(r"(?:\|\||&&|\|)\s*$", lines[-1]):
            lines[-1] = lines[-1].rstrip() + " " + line.strip()
        elif lines and open_group_depth(lines[-1]) > 0:
            lines[-1] = lines[-1].rstrip() + "; " + line.strip()
        else:
            lines.append(line)
    return lines


def fallback_group(rest: str) -> str:
    """The fallback after ||: a whole { } or ( ) group, or one simple command."""
    if rest[:1] not in ("{", "("):
        return re.split(r";|&&|\|\||\||\)", rest)[0].strip()
    depth = 0
    for index, char in enumerate(rest):
        depth += (char in "{(") - (char in "})")
        if depth == 0:
            return rest[1:index].strip()
    return rest[1:].strip()


def rescue_finding(line: str, script: str, start: int) -> str | None:
    """Why the || fallback starting at line[start:] discards the failure, or None."""
    group = fallback_group(line[start:].lstrip())
    if re.search(r"\b(?:exit|return)\b(?!\s+0\b)", group):
        return None
    capture = re.fullmatch(r"(\w+)=\$\?", group)
    if capture:
        uses = re.findall(r"\$\{?" + capture.group(1) + r"\b", script)
        return None if uses else f"captures the exit status in {capture.group(1)} but never reads it"
    words = group.replace(";", " ").split()
    first = words[0] if words else ""
    if first in ("exit", "return"):
        return f"turns a failure into success with {first} 0"
    if first in ("true", ":"):
        rescued = LIST_START.split(line[:start - 2])[-1]
        commands = [command.split() for command in re.split(r"\|\||&&|\|", rescued)]
        if commands and all(words and words[0] in DIAGNOSTIC_COMMANDS for words in commands):
            return None
        return f"discards a failure with || {first}"
    if first in ("echo", "printf"):
        return f"replaces a failure with {first} and no exit"
    return None


def unprotected_pipe(lines: list[str]) -> bool:
    """True when a pipe runs before set -o pipefail is in force, in script order.

    Only an unconditional top-level set -o pipefail counts: one at the start of a
    list, outside any if, loop, case, { } or ( ) and not part of a pipeline."""
    depth, enabled = 0, False
    for line in lines:
        tokens = [t for t in SHELL_TOKEN.findall(executable_text(line)) if t.strip()]
        previous = ";"
        for index, token in enumerate(tokens):
            following = tokens[index + 1] if index + 1 < len(tokens) else ";"
            if token == "|":
                if not enabled:
                    return True
            elif token == "(":
                depth += 1
            elif token == ")":
                depth -= 1
            elif token not in ("||", "&&", ";", "&"):
                words = token.split()
                while words and words[0] in ("then", "do", "else", "elif"):
                    words = words[1:]
                first = words[0] if words else ""
                if first in BLOCK_OPENERS:
                    depth += 1
                elif first in BLOCK_CLOSERS:
                    depth -= 1
                elif (depth == 0 and previous in (";", "&") and following not in ("|", "&&", "||")
                      and PIPEFAIL_ON.fullmatch(" ".join(words))):
                    enabled = True
            previous = token
    return False


def run_script_findings(path: str, number: int, label: str, script: str, shell: str | None,
                        windows: bool) -> list[str]:
    """Failure-policy findings for one run script."""
    where = f"{path}:{number}: step {label}"
    if shell is None and windows:
        return [f"{where} runs on Windows with the default shell; set shell: bash so failures "
                "can be checked"]
    if shell not in (None, "bash", "sh"):
        return [f"{where} uses shell {shell}; this check reads only bash and sh run steps"]
    findings = []
    lines = shell_script_lines(script)
    for line in lines:
        executable = executable_text(line)
        if ERREXIT_OFF.search(executable):
            findings.append(f"{where} turns off errexit or pipefail with set +; a failing "
                            "command must fail the step")
        for match in re.finditer(r"\|\|", executable):
            reason = rescue_finding(executable, script, match.end())
            if reason:
                findings.append(f"{where} {reason}")
    if shell != "bash" and unprotected_pipe(lines):
        findings.append(f"{where} pipes commands without pipefail; use shell: bash or "
                        "set -o pipefail so a failing command is not hidden")
    return findings


def workflow_failure_findings(workflows: dict[str, str]) -> list[str]:
    """No workflow step may silently discard a failure (#15).

    A job may not set continue-on-error. A step may only when its name says
    (advisory, or when a later step of the same job reads steps.<id>.outcome
    to enforce it; .conclusion does not count, because continue-on-error makes
    it success. Run scripts may not turn errexit or pipefail off, discard a
    failure with || true, || :, || exit 0 or || echo (|| true after head, tail,
    cat, echo or printf is diagnostic output and is allowed), or capture $? in
    a variable they never read. Scripts not run by shell: bash have no pipefail,
    so a pipe needs set -o pipefail; shells other than bash and sh, and the
    Windows default shell, fail closed. The reader handles plain block YAML; any
    other form in the workflow fails closed."""
    findings: list[str] = []
    for path, text in sorted(workflows.items()):
        findings.extend(workflow_failure_file_findings(path, text))
    return findings


def workflow_failure_file_findings(path: str, text: str) -> list[str]:
    """Failure-policy findings for one workflow file."""
    errors: list[tuple[int, str]] = []
    root = workflow_root(text, errors)
    findings = [f"{path}:{number}: {message}" for number, message in errors]
    default_shell = yaml_scalar(yaml_get(root, "defaults", "run", "shell")) or None
    jobs = yaml_get(root, "jobs")
    if not isinstance(jobs, dict):
        return findings
    for job_name, (_job_line, job) in jobs.items():
        if not isinstance(job, dict):
            continue
        if "continue-on-error" in job and yaml_scalar(job["continue-on-error"][1]) != "false":
            findings.append(f"{path}:{job['continue-on-error'][0]}: job {job_name} sets "
                            "continue-on-error; a failing job must fail the workflow")
        shell = yaml_scalar(yaml_get(job, "defaults", "run", "shell")) or default_shell
        windows = "windows" in yaml_scalar(yaml_get(job, "runs-on")).casefold()
        steps = yaml_get(job, "steps")
        if "steps" in job and not isinstance(steps, list):
            findings.append(f"{path}:{job['steps'][0]}: job {job_name} declares its steps in a "
                            "form this check cannot read; write steps as a block sequence")
        for index, (step_line, step) in enumerate(steps if isinstance(steps, list) else []):
            if not isinstance(step, dict):
                findings.append(f"{path}:{step_line}: job {job_name} has a step this check "
                                "cannot read; write each step as a block mapping")
                continue
            name = yaml_scalar(yaml_get(step, "name"))
            label = f"{job_name}/{name or index + 1}"
            if "continue-on-error" in step and yaml_scalar(step["continue-on-error"][1]) != "false":
                step_id = yaml_scalar(yaml_get(step, "id"))
                later = "\n".join(yaml_text(node) for _, node in steps[index + 1:])
                enforced = bool(step_id) and re.search(
                    r"\bsteps\." + re.escape(step_id) + r"\.outcome\b", later) is not None
                if "(advisory" not in name.casefold() and not enforced:
                    findings.append(f"{path}:{step['continue-on-error'][0]}: step {label} sets "
                                    "continue-on-error; mark it (advisory) in its name or "
                                    "enforce steps.<id>.outcome in a later step")
            if "run" in step:
                findings.extend(run_script_findings(
                    path, step["run"][0], label, yaml_scalar(step["run"][1]),
                    yaml_scalar(yaml_get(step, "shell")) or shell, windows))
    return findings


CREDENTIAL_EXPRESSION = re.compile(
    r"\$\{\{[^}]*\b(?:secrets\.|github\.token\b|steps\.[\w-]+\.outputs\.token\b)")
DEBUG_LOGGING = re.compile(r"^(?:ACTIONS_STEP_DEBUG|ACTIONS_RUNNER_DEBUG)$")
# An option argument starts with a word character, so "+o -A" can only be read
# as two options: with [\w-]+ the two readings made the repetition exponential.
XTRACE = re.compile(r"\b(?:set|bash|sh)\s+(?:(?:[-+][A-Za-z]*o\s+\w[\w-]*|[-+][A-Za-z]+|--[\w-]+)\s+)*"
                    r"(?:-[A-Za-z]*x|-[A-Za-z]*o\s+xtrace\b)")
FILE_REDIRECT = re.compile(r"(?<![2-9>])>>?(?!&)\s*(?!/dev/(?:stderr|stdout|tty|fd/[12])\b)[^\s&|;)]")
TRACING_SHELL = re.compile(r"\s-[A-Za-z]*x|\s-o\s+xtrace\b")
PRINT_COMMAND = re.compile(r"(?:^|[;&|(]|\b(?:then|do|else)\b)\s*(echo|printf)\b((?:[^;&|)]|[<>]&|&>)*)(.?)")
DUMP_ENVIRONMENT = re.compile(r"(?:^|[;&|(]|\b(?:then|do|else)\b)\s*(?:env|printenv|export\s+-p|set)\s*(?:$|[;&|)>])")


def credential_names(*envs: Any) -> set[str]:
    """Names of env entries whose value is a secret, the job token or a minted token.

    The env mappings are merged in the order given (workflow, job, step), so a
    later level overrides an earlier one before the values are classified."""
    effective: dict[str, Any] = {}
    for env in envs:
        if isinstance(env, dict):
            effective.update((key, value) for key, (_, value) in env.items())
    return {key for key, value in effective.items()
            if isinstance(value, str) and CREDENTIAL_EXPRESSION.search(value)}


def references(text: str, names: set[str]) -> list[str]:
    """The credential names that text expands as $NAME or ${NAME}."""
    return sorted(name for name in names
                  if re.search(r"\$\{?" + re.escape(name) + r"\b", text))


def defaults_shell(node: Any) -> tuple[int, str] | None:
    """The line and value of defaults.run.shell in a workflow or job, or None."""
    run = yaml_get(node, "defaults", "run")
    if isinstance(run, dict) and "shell" in run:
        return run["shell"][0], yaml_scalar(run["shell"][1])
    return None


def inside_substitution(line: str, position: int) -> bool:
    """Whether line[position] lies inside an open $( ) or backtick substitution.

    A plain ( ) subshell inherits stdout, so only a substitution captures."""
    groups: list[bool] = []
    backtick = False
    index = 0
    while index < position:
        if line.startswith("$(", index):
            groups.append(True)
            index += 2
            continue
        char = line[index]
        if char == "`":
            backtick = not backtick
        elif char == "(":
            groups.append(False)
        elif char == ")" and groups:
            groups.pop()
        index += 1
    return backtick or any(groups)


def writes_to_log(match: re.Match[str]) -> bool:
    """Whether an echo or printf matched by PRINT_COMMAND writes to the job log.

    Output piped into a command, captured by $( ) or redirected to a file is
    not a log write; stderr and /dev/stdout redirections still are, and so is
    the output of a plain ( ) subshell."""
    return (match.group(3) != "|" and not inside_substitution(match.string, match.start(1))
            and not FILE_REDIRECT.search(executable_text(match.group(2))))


def derived_value_masked(lines: list[str], index: int) -> bool:
    """Whether lines[index] assigns a derived value that is masked before any other use.

    The line must be NAME=$( ... ) with nothing after the substitution, and the
    first later line that expands $NAME must echo or printf its ::add-mask::
    line to stdout, with no redirection, so that the runner reads it."""
    line = lines[index]
    assignment = re.match(r'\s*(?:(?:export|local|declare|readonly)\s+)?([A-Za-z_]\w*)=("?)\$\(', line)
    if not assignment:
        return False
    end = substitution_end(line, assignment.end() - 2)
    if line[end:].strip() != assignment.group(2):
        return False
    name = assignment.group(1)
    for later in lines[index + 1:]:
        if references(later, {name}):
            mask = re.compile(r"::add-mask::\$\{?" + re.escape(name) + r"\b")
            return any(mask.search(match.group(2)) and writes_to_log(match)
                       and ">" not in executable_text(match.group(2))
                       for match in PRINT_COMMAND.finditer(later))
    return False


def secret_output_findings(workflows: dict[str, str]) -> list[str]:
    """Secret material is never written to diagnostic output (#15).

    GitHub masks registered secrets in logs, but not values derived from them,
    and a trace prints every expanded word. A workflow therefore may not:
    expand a secret or token expression inside a run script (pass it through
    env instead); turn on shell tracing (set -x, set -o xtrace, bash -x) or
    set ACTIONS_STEP_DEBUG / ACTIONS_RUNNER_DEBUG; and, in a step whose env
    holds a credential, echo or printf that credential to the log, dump the
    environment (env, printenv, export -p, bare set), or derive a value from
    it with base64 unless the value is assigned to a variable whose first later
    use prints its ::add-mask:: line to stdout. Tracing counts in a step shell
    and in defaults.run.shell at workflow or job level; text inside quoted
    strings is not a command. A print piped into another command, captured by
    $( ) or redirected to a file is not a log write; one sent to stderr is. The
    check reads text; it cannot follow a credential copied into another
    variable."""
    findings: list[str] = []
    for path, text in sorted(workflows.items()):
        for number, line in enumerate(text.splitlines(), 1):
            key = re.match(r"\s*(?:-\s+)?([\w.-]+)\s*:", line)
            if key and DEBUG_LOGGING.match(key.group(1)):
                findings.append(f"{path}:{number}: {key.group(1)} turns on debug logging, which can "
                                "print secret-derived values; leave it to a one-off re-run")
        root = workflow_root(text, [])
        declared = defaults_shell(root)
        if declared and TRACING_SHELL.search(declared[1]):
            findings.append(f"{path}:{declared[0]}: defaults.run.shell runs every step's shell with "
                            "tracing; a trace prints every expanded value")
        jobs = yaml_get(root, "jobs")
        for job_name, (_, job) in (jobs.items() if isinstance(jobs, dict) else []):
            declared = defaults_shell(job)
            if declared and TRACING_SHELL.search(declared[1]):
                findings.append(f"{path}:{declared[0]}: job {job_name} defaults.run.shell runs every "
                                "step's shell with tracing; a trace prints every expanded value")
            steps = yaml_get(job, "steps")
            for index, (_step_line, step) in enumerate(steps if isinstance(steps, list) else []):
                if not isinstance(step, dict):
                    continue
                label = f"{job_name}/{yaml_scalar(yaml_get(step, 'name')) or index + 1}"
                shell = yaml_scalar(yaml_get(step, "shell"))
                if TRACING_SHELL.search(shell):
                    findings.append(f"{path}:{step['shell'][0]}: step {label} runs its shell with "
                                    "tracing; a trace prints every expanded value")
                if "run" not in step:
                    continue
                run_line, script = step["run"][0], yaml_scalar(step["run"][1])
                if CREDENTIAL_EXPRESSION.search(script):
                    findings.append(f"{path}:{run_line}: step {label} expands a secret or token inside "
                                    "its script; pass it through env and read the variable")
                names = credential_names(yaml_get(root, "env"), yaml_get(job, "env"), yaml_get(step, "env"))
                lines = shell_script_lines(script)
                for line_index, line in enumerate(lines):
                    command = executable_text(line)
                    if XTRACE.search(command):
                        findings.append(f"{path}:{run_line}: step {label} turns on shell tracing "
                                        "(set -x); a trace prints every expanded value")
                    if not names:
                        continue
                    if DUMP_ENVIRONMENT.search(command):
                        findings.append(f"{path}:{run_line}: step {label} dumps its environment, "
                                        f"which holds {', '.join(sorted(names))}")
                    for match in PRINT_COMMAND.finditer(line):
                        printed = references(match.group(2), names)
                        if printed and "::add-mask::" not in match.group(2) and writes_to_log(match):
                            findings.append(f"{path}:{run_line}: step {label} prints "
                                            f"{', '.join(printed)} to the log")
                    derived = references(line, names)
                    if (derived and re.search(r"\bbase64\b", command)
                            and not derived_value_masked(lines, line_index)):
                        findings.append(f"{path}:{run_line}: step {label} derives a value from "
                                        f"{', '.join(derived)} with base64; GitHub masks the credential, not values "
                                        "derived from it, so assign the derived value to a variable and make "
                                        "::add-mask:: its first use")
    return findings


HEALTH_WORKFLOW = ".github/workflows/workflow-health.yml"
CRON_NUMBER = re.compile(r"\d+")


def cron_cadence_hours(cron: str) -> int | None:
    """Hours between the runs of a daily or weekly cron; None for any other form.

    Daily is "minute hour * * *" and weekly "minute hour * * weekday", each
    field a single number."""
    fields = cron.split()
    if len(fields) != 5 or not all(CRON_NUMBER.fullmatch(field) for field in fields[:2]):
        return None
    minute, hour, day, month, weekday = fields
    if int(minute) > 59 or int(hour) > 23 or day != "*" or month != "*":
        return None
    if weekday == "*":
        return 24
    if CRON_NUMBER.fullmatch(weekday) and int(weekday) <= 7:
        return 168
    return None


def freshness_hours(cadence: int) -> int:
    """Hours without a successful scheduled run before a workflow counts as stale.

    One missed run is tolerated, because GitHub may drop a scheduled run when
    it is under load, and six more hours cover queueing delays."""
    return 2 * cadence + 6


def scheduled_workflows(workflows: dict[str, str]) -> tuple[dict[str, tuple[str, int]], list[str]]:
    """Each workflow with on.schedule as path -> (name, cadence in hours), and findings.

    A scheduled workflow must have a name and exactly one daily or weekly cron,
    so scheduled-run health can follow it and derive its cadence. Workflows
    with an unreadable schedule are left out of the mapping and reported."""
    scheduled: dict[str, tuple[str, int]] = {}
    findings: list[str] = []
    for path, text in sorted(workflows.items()):
        root = workflow_root(text, [])
        schedule = yaml_get(root, "on", "schedule")
        if schedule is None:
            continue
        line = root["on"][0] if isinstance(root, dict) and "on" in root else 1
        crons = [yaml_scalar(yaml_get(item, "cron")) for _, item in schedule] if isinstance(schedule, list) else []
        cadence = cron_cadence_hours(crons[0]) if len(crons) == 1 else None
        name = yaml_scalar(yaml_get(root, "name"))
        if cadence is None:
            findings.append(f"{path}:{line}: schedule must be one daily or weekly cron "
                            "(minute hour * * * or minute hour * * weekday), so scheduled-run "
                            "health can derive its cadence")
        if not name:
            findings.append(f"{path}:{line}: a scheduled workflow needs a name; "
                            f"{HEALTH_WORKFLOW} follows it by name")
        if cadence is not None and name:
            scheduled[path] = (name, cadence)
    return scheduled, findings


def scheduled_health_findings(workflows: dict[str, str]) -> list[str]:
    """Every scheduled workflow is followed by an independent health check (#15).

    The health workflow must itself be scheduled and must run after each
    other scheduled workflow completes on main, so a schedule that stops,
    including its own, is seen by a run that does not depend on it."""
    scheduled, findings = scheduled_workflows(workflows)
    names: dict[str, str] = {}
    for path, (name, _) in sorted(scheduled.items()):
        if name in names:
            findings.append(f"{path}: scheduled workflow name {name!r} is also used by {names[name]}; "
                            "names must be unique so the health check follows the right one")
        names.setdefault(name, path)
    if not scheduled and not findings:
        return findings
    if HEALTH_WORKFLOW not in scheduled:
        findings.append(f"{HEALTH_WORKFLOW}: missing or not scheduled; scheduled workflows need "
                        "an independent health check")
        return findings
    root = workflow_root(workflows[HEALTH_WORKFLOW], [])
    run = yaml_get(root, "on", "workflow_run")

    def values(key: str) -> list[str]:
        node = yaml_get(run, key)
        return sorted(yaml_scalar(item) for _, item in node) if isinstance(node, list) else []

    expected = sorted(name for path, (name, _) in scheduled.items() if path != HEALTH_WORKFLOW)
    unreadable = {yaml_scalar(yaml_get(workflow_root(text, []), "name")) for path, text in workflows.items()
                  if path not in scheduled and yaml_get(workflow_root(text, []), "on", "schedule") is not None}
    listed = values("workflows")
    for name in sorted(set(expected) - set(listed)):
        findings.append(f"{HEALTH_WORKFLOW}: on.workflow_run.workflows does not list "
                        f"scheduled workflow {name!r}")
    for name in sorted(set(listed) - set(expected) - unreadable):
        findings.append(f"{HEALTH_WORKFLOW}: on.workflow_run.workflows lists {name!r}, "
                        "which is not another scheduled workflow")
    if values("types") != ["completed"]:
        findings.append(f"{HEALTH_WORKFLOW}: on.workflow_run.types must be exactly [completed]")
    if values("branches") != ["main"]:
        findings.append(f"{HEALTH_WORKFLOW}: on.workflow_run.branches must be exactly [main], "
                        "where scheduled workflows run")
    return findings


# Each package host has its own workbook module, and Excel fixes its name. It is
# copied into the host and never imported beside another.
DOCUMENT_MODULE = "ThisWorkbook"


def duplicate_component_findings(paths: list[str]) -> list[str]:
    """Report every component file whose name an earlier one already uses."""
    findings: list[str] = []
    names: set[str] = set()
    for path in paths:
        name = Path(path).stem
        if name != DOCUMENT_MODULE and name.casefold() in names:
            findings.append(f"{path}: duplicate component name")
        names.add(name.casefold())
    return findings


def run_check(root: Path) -> dict[str, Any]:
    tracked = tracked_files(root)
    findings = [f"Missing tracked source: {p}" for p in sorted(REQUIRED - tracked)]
    public_procedures: set[str] = set()
    paths = sorted(p for p in tracked if Path(p).suffix.lower() in {".bas", ".cls", ".frm"})
    findings += duplicate_component_findings(paths)
    for path in paths:
        text = (root / path).read_bytes().decode("cp1252")
        matches = re.findall(r'^Attribute VB_Name = "([^"]+)"\s*$', text, re.M)
        if matches != [Path(path).stem]:
            findings.append(f"{path}: VB_Name must match the filename exactly")
        if not any(re.fullmatch(r"\s*Option Explicit\s*", strip_vba(line), re.I)
                   for line in text.splitlines()):
            findings.append(f"{path}: missing Option Explicit")
        if path.endswith(".bas") and path.startswith("src/"):
            public_procedures.update(name.casefold() for name in re.findall(
                r"^\s*Public\s+(?:Sub|Function)\s+(\w+)", text, re.M | re.I))
        if path.endswith(".frm"):
            findings.extend(form_resource_findings(
                path, text, tracked, lambda companion: (root / companion).stat().st_size))
    findings.extend(demo_builder_findings(
        {p: (root / p).read_bytes().decode("cp1252") for p in paths}))
    findings.extend(label_hook_binding_findings(
        {p: (root / p).read_bytes().decode("cp1252") for p in paths}))
    findings.extend(key_hook_binding_findings(
        {p: (root / p).read_bytes().decode("cp1252") for p in paths}))
    findings.extend(harness_layout_findings(
        {p: (root / p).read_bytes().decode("cp1252") for p in paths if p.startswith(("test/", "demo/test/"))}))
    sources = {p: (root / p).read_bytes().decode("cp1252") for p in paths
               if p.startswith(("src/", "demo/"))}
    findings.extend(demo_references_in_production(
        {p: t for p, t in sources.items() if p.startswith("src/")},
        {p: t for p, t in sources.items() if p.startswith("demo/")}))
    workflows = {p: (root / p).read_text(encoding="utf-8") for p in sorted(tracked)
                 if p.startswith(".github/workflows/") and p.endswith((".yml", ".yaml"))}
    findings.extend(workflow_environment_findings(workflows))
    findings.extend(workflow_failure_findings(workflows))
    findings.extend(scheduled_health_findings(workflows))
    findings.extend(secret_output_findings(workflows))
    ribbon = root / "src/ribbon/customUI.xml"
    if ribbon.is_file():
        try:
            for callback in ribbon_callbacks(ribbon.read_bytes()):
                if callback.casefold() not in public_procedures:
                    findings.append(f"Ribbon callback has no production public procedure: {callback}")
        except (ValueError, expat.ExpatError) as error:
            findings.append(f"Invalid Ribbon XML: {error}")
    version = (root / "VERSION").read_text().strip()
    if not re.fullmatch(r"(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)", version):
        findings.append("VERSION must contain MAJOR.MINOR.PATCH")
    return {"schema_version": 1, "status": "fail" if findings else "pass",
            "components": len(paths), "findings": findings}


def main() -> int:
    options = parse_report_args(sys.argv[1:])
    return run_gate(options, build=lambda: run_check(options.root),
                    markdown=lambda r: "Source integrity: " + r["status"].upper() + "\n"
                    + "\n".join(r["findings"]), errors=(OSError, RuntimeError, ValueError))


if __name__ == "__main__":
    raise SystemExit(main())
