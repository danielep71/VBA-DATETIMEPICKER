#!/usr/bin/env python3
"""Validate VBA procedure structure and that jump targets resolve inside the owning procedure.

Every Sub, Function or Property opener must be closed by the End statement of the
same kind before the next opener, and an Exit Sub / Function / Property must match
the kind of its enclosing procedure (#15).

Every component and every procedure must also carry the house documentation header:
80-column banners and the house fields in order. A component header ends with a valid
UPDATED date; a procedure header ends with the inline ``' Author: <name>`` and
``' Updated: YYYY-MM-DD`` lines instead (#15, #305).

With ``--base`` (a pull request's base revision), a procedure whose code changed
since the merge base must also carry a later Updated date than it had there; the
base may still use the former UPDATED field. Code
is compared without comments, blank lines, indentation, line continuations or the
case of identifiers, so a reformat keeps its date (#15)."""

from __future__ import annotations

import datetime
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from _gatelib import git_bytes as git
from _gatelib import parse_report_args, run_gate
from check_vba_conditionals import reachable_sources

VBA_SUFFIXES = {".bas", ".cls", ".frm"}
TOOL_NAME = "Procedure structure and VBA jumps"

PROC_OPEN = re.compile(
    r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)\b",
    re.IGNORECASE,
)
PROC_CLOSE = re.compile(r"^\s*End\s+(Sub|Function|Property)\b", re.IGNORECASE)
PROC_EXIT = re.compile(r"\bExit\s+(Sub|Function|Property)\b", re.IGNORECASE)
NAMED_LABEL = re.compile(r"^\s*([A-Za-z_]\w*|\d+):")
NUMBERED_LABEL = re.compile(r"^\s*(\d+)(?=\s|$)")
JUMP = re.compile(
    r"\b(GoTo|GoSub|Resume)\b(?:\s+([A-Za-z_]\w*|\d+|-1))?",
    re.IGNORECASE,
)

HEADER_FIELDS = (
    "PURPOSE",
    "WHY THIS EXISTS",
    "INPUTS",
    "RETURNS",
    "BEHAVIOR",
    "ERROR POLICY",
    "DEPENDENCIES",
    "NOTES",
    "UPDATED",
)
PROCEDURE_FIELDS = HEADER_FIELDS[:-1]
BANNER_WIDTH = 80
BANNER_LINE = re.compile(r"^'([-=])\1{9,}\s*$")
FIELD_LABEL = re.compile(r"^' ([A-Z][A-Z ]*[A-Z])\s*$")
FIELD_TEXT = re.compile(r"^'   \s*\S")
UPDATED_DATE = re.compile(r"^'   (\d{4}-\d{2}-\d{2})\s*$")
SIGNOFF = re.compile(r"^' (?:Author|Updated):")
AUTHOR_LINE = re.compile(r"^' Author: (\S.*?)\s*$")
UPDATED_LINE = re.compile(r"^' Updated: (\d{4}-\d{2}-\d{2})\s*$")
COMPONENT_TITLE = re.compile(r"^' (MODULE|CLASS): ([A-Za-z_]\w*)(?: \([^)]*\))?\s*$")
VB_NAME = re.compile(r'^Attribute\s+VB_Name\s*=\s*"([^"]*)"', re.IGNORECASE)
PREDECLARED = re.compile(r"^Attribute\s+VB_PredeclaredId\s*=\s*True\b", re.IGNORECASE)
PREAMBLE = re.compile(r"^(?:Attribute|Option)\s", re.IGNORECASE)




def tracked_vba(root: Path) -> list[str]:
    completed = git(root, "ls-files", "-z")
    if completed.returncode != 0:
        raise RuntimeError(completed.stderr.decode("utf-8", errors="replace").strip())
    paths: list[str] = []
    for item in completed.stdout.split(b"\0"):
        if not item:
            continue
        relative = item.decode("utf-8", errors="surrogateescape")
        if Path(relative).suffix.casefold() in VBA_SUFFIXES:
            paths.append(relative)
    return sorted(paths)


def strip_vba(raw: str) -> str:
    result: list[str] = []
    in_string = False
    index = 0
    while index < len(raw):
        char = raw[index]
        if char == '"':
            if in_string and index + 1 < len(raw) and raw[index + 1] == '"':
                result.extend('  ')
                index += 2
                continue
            in_string = not in_string
            result.append(' ')
            index += 1
            continue
        if char == "'" and not in_string:
            break
        result.append(' ' if in_string else char)
        index += 1
    text = "".join(result)
    if re.match(r"^\s*Rem(?:\s|$)", text, re.IGNORECASE):
        return ""
    # A Rem comment may follow a numeric line label: keep only the label.
    numbered_rem = re.match(r"^(\s*\d+)\s+Rem(?:\s|$)", text, re.IGNORECASE)
    if numbered_rem:
        return numbered_rem.group(1)
    # A Rem comment may also follow a statement separator; strings are blanked,
    # so a colon here is always a separator.
    inline_rem = re.search(r":\s*Rem(?:\s|$)", text, re.IGNORECASE)
    if inline_rem:
        text = text[:inline_rem.start() + 1]
    return text.rstrip()


def logical_statements(lines: list[str]) -> list[tuple[int, int, str]]:
    statements: list[tuple[int, int, str]] = []
    buffer: list[str] = []
    start = 0
    for number, raw in enumerate(lines, start=1):
        code = strip_vba(raw)
        if not buffer:
            start = number
        continued = bool(re.search(r"\s_\s*$", code))
        if continued:
            code = re.sub(r"\s_\s*$", " ", code)
            buffer.append(code)
            continue
        buffer.append(code)
        statements.append((start, number, " ".join(part.strip() for part in buffer)))
        buffer.clear()
    if buffer:
        statements.append((start, len(lines), " ".join(part.strip() for part in buffer)))
    return statements


def label_at_start(code: str) -> str | None:
    match = NAMED_LABEL.match(code)
    if match:
        return match.group(1)
    match = NUMBERED_LABEL.match(code)
    return match.group(1) if match else None


def _statement_jumps(code: str) -> list[tuple[str, str]]:
    """Labelled jump targets in one statement, as ``(operation, target)``.

    ``Resume``/``Resume Next`` and ``On Error GoTo 0``/``-1`` name no label and are skipped.
    """
    jumps: list[tuple[str, str]] = []
    for match in JUMP.finditer(code):
        operation = match.group(1).casefold()
        target = match.group(2)
        prefix = code[: match.start()].casefold()
        if operation == "resume" and (target is None or target.casefold() == "next"):
            continue
        if operation == "goto" and target in {"0", "-1"} and re.search(
            r"\bon\s+error\s*$", prefix
        ):
            continue
        if target is None:
            continue
        jumps.append((match.group(1), target))
    return jumps


def _record_label(
    path: str, current: dict[str, Any], code: str, start_line: int, findings: list[dict[str, Any]]
) -> None:
    """Register a statement's leading label in its procedure; report a duplicate."""
    label = label_at_start(code)
    if label is None:
        return
    key = label.casefold()
    labels = current["labels"]
    if key in labels:
        findings.append(
            {
                "path": path,
                "procedure": current["name"],
                "line": start_line,
                "target": label,
                "message": (
                    f"Duplicate label {label!r} in procedure {current['name']}; "
                    f"first defined at line {labels[key]}."
                ),
            }
        )
    else:
        labels[key] = start_line


def _unresolved_jump_findings(path: str, procedures: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Jumps whose target label is not defined in the same procedure."""
    findings: list[dict[str, Any]] = []
    for procedure in procedures:
        labels = procedure["labels"]
        for start_line, end_line, operation, target in procedure["jumps"]:
            if target.casefold() not in labels:
                findings.append(
                    {
                        "path": path,
                        "procedure": procedure["name"],
                        "line": start_line,
                        "end_line": end_line,
                        "operation": operation,
                        "target": target,
                        "message": (
                            f"{operation} target {target!r} is not defined in "
                            f"procedure {procedure['name']}."
                        ),
                    }
                )
    return findings


def procedure_kind(procedure: dict[str, Any]) -> str:
    """Sub, Function or Property, folded, as End and Exit name it."""
    return str(procedure["kind"]).split()[0].casefold()


def analyze_component(path: str, text: str) -> list[dict[str, Any]]:
    findings: list[dict[str, Any]] = []
    procedures: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None

    for start_line, end_line, code in logical_statements(text.splitlines()):
        stripped = code.strip()
        if not stripped or stripped.startswith("#"):
            continue

        opener = PROC_OPEN.match(code)
        if opener and " declare " not in f" {code.casefold()} ":
            if current is not None:
                findings.append(
                    {
                        "path": path,
                        "procedure": current["name"],
                        "line": start_line,
                        "message": (
                            f"Procedure {current['name']} opened at line "
                            f"{current['start_line']} has no closing statement before "
                            f"{opener.group(2)}."
                        ),
                    }
                )
            current = {
                "name": opener.group(2),
                "kind": opener.group(1),
                "start_line": start_line,
                "labels": {},
                "jumps": [],
            }
            procedures.append(current)
            continue

        closer = PROC_CLOSE.match(code)
        if closer:
            if current is not None and closer.group(1).casefold() != procedure_kind(current):
                findings.append(
                    {
                        "path": path,
                        "procedure": current["name"],
                        "line": start_line,
                        "message": (
                            f"End {closer.group(1).title()} closes {current['kind']} "
                            f"{current['name']} opened at line {current['start_line']}."
                        ),
                    }
                )
            if current is None:
                findings.append(
                    {
                        "path": path,
                        "procedure": None,
                        "line": start_line,
                        "message": "Procedure closing statement has no owning procedure.",
                    }
                )
            current = None
            continue

        if current is None:
            continue

        for exit_match in PROC_EXIT.finditer(code):
            if exit_match.group(1).casefold() != procedure_kind(current):
                findings.append(
                    {
                        "path": path,
                        "procedure": current["name"],
                        "line": start_line,
                        "message": (
                            f"Exit {exit_match.group(1).title()} inside {current['kind']} "
                            f"{current['name']}."
                        ),
                    }
                )
        _record_label(path, current, code, start_line, findings)
        current["jumps"].extend(
            (start_line, end_line, operation, target) for operation, target in _statement_jumps(code)
        )

    if current is not None:
        findings.append(
            {
                "path": path,
                "procedure": current["name"],
                "line": current["start_line"],
                "message": f"Procedure {current['name']} is not closed.",
            }
        )

    findings.extend(_unresolved_jump_findings(path, procedures))
    return findings


def banner_width_findings(path: str, lines: list[str]) -> list[dict[str, Any]]:
    """Banner lines (an apostrophe and a run of dashes or equals) must be 80 columns."""
    findings: list[dict[str, Any]] = []
    for number, line in enumerate(lines, start=1):
        width = len(line.rstrip())
        if BANNER_LINE.match(line) and width != BANNER_WIDTH:
            findings.append(
                {
                    "path": path,
                    "procedure": None,
                    "line": number,
                    "message": f"Banner is {width} columns wide, not {BANNER_WIDTH}.",
                }
            )
    return findings


def is_date(text: str) -> bool:
    """Whether ``text`` is a real ``YYYY-MM-DD`` date."""
    try:
        datetime.date.fromisoformat(text)
    except ValueError:
        return False
    return True


def field_findings(
    lines: list[str], start: int, owner: str, extra_fields: bool = False, procedure: bool = False
) -> list[tuple[int, str]]:
    """Problems in the documentation fields that begin at ``lines[start]``.

    The fields run to the first banner after them. A component header holds the nine
    house fields once each and in order; with ``extra_fields``, other labels may stand
    between NOTES and UPDATED. A procedure header (``procedure``) holds the first eight,
    then a lone apostrophe, ``' Author: <name>`` and ``' Updated: YYYY-MM-DD``. Returns
    ``(index, message)`` pairs, the index pointing into ``lines``.
    """
    fields = PROCEDURE_FIELDS if procedure else HEADER_FIELDS
    problems: list[tuple[int, str]] = []
    labels: list[tuple[int, str]] = []
    texts: dict[int, list[int]] = {}
    index = start
    while (index < len(lines) and lines[index].startswith("'") and not BANNER_LINE.match(lines[index])
           and not (procedure and SIGNOFF.match(lines[index]))):
        line = lines[index].rstrip()
        label = FIELD_LABEL.match(line)
        if label:
            labels.append((index, label.group(1)))
            texts[index] = []
        elif line != "'":
            if not labels:
                problems.append((index, f"{owner} header has text before its first field."))
            elif not FIELD_TEXT.match(line):
                problems.append((index, f"{owner} header text must be indented three spaces."))
            else:
                texts[labels[-1][0]].append(index)
        index += 1
    signoff = index
    if procedure:
        problems.extend(signoff_findings(lines, signoff, owner, labels))
        index = signoff + 2 if signoff < len(lines) and SIGNOFF.match(lines[signoff]) else signoff
    if index >= len(lines) or not BANNER_LINE.match(lines[index]):
        problems.append((min(index, len(lines) - 1), f"{owner} header is not closed by a banner."))
    # In a procedure, a former UPDATED field is reported once, by signoff_findings.
    names = [name for _, name in labels if not (procedure and name == "UPDATED")]
    house = [name for name in names if name in fields]
    if procedure:
        in_order = names == list(fields)
    else:
        in_order = (
            (extra_fields or len(names) == len(fields))
            and len(house) == len(fields)
            and names[: len(fields) - 1] == list(fields[:-1])
            and names[-1:] == ["UPDATED"]
        )
    if house != list(fields) or not in_order:
        missing = [name for name in fields if name not in names]
        unexpected = [] if extra_fields else [name for name in names if name not in fields]
        if missing:
            detail = f"missing {', '.join(missing)}"
        elif unexpected:
            detail = f"unexpected {', '.join(unexpected)}"
        else:
            detail = "fields out of order"
        problems.append((start, f"{owner} header fields are not the house fields in order ({detail})."))
        return problems
    for position, name in labels:
        if procedure and name == "UPDATED":
            continue
        if not texts[position]:
            problems.append((position, f"{owner} header field {name} is empty; write None instead."))
    if procedure:
        return problems
    updated_at = labels[-1][0]
    updated = texts[updated_at]
    date = UPDATED_DATE.match(lines[updated[0]]) if len(updated) == 1 else None
    if updated and not (date and is_date(date.group(1))):
        problems.append((updated_at, f"{owner} header UPDATED must be one valid YYYY-MM-DD date."))
    return problems


def signoff_findings(
    lines: list[str], index: int, owner: str, labels: list[tuple[int, str]]
) -> list[tuple[int, str]]:
    """Problems in the Author and Updated lines that must end a procedure header at ``index``."""
    if any(name == "UPDATED" for _, name in labels):
        position = next(position for position, name in labels if name == "UPDATED")
        return [(position, f"{owner} header ends with an UPDATED field; write the "
                           "' Author: <name> and ' Updated: YYYY-MM-DD lines instead.")]
    if index >= len(lines) or not SIGNOFF.match(lines[index]):
        return [(min(index, len(lines) - 1), f"{owner} header must end with ' Author: <name> and "
                                             "' Updated: YYYY-MM-DD before its closing banner.")]
    problems: list[tuple[int, str]] = []
    if lines[index - 1].rstrip() != "'":
        problems.append((index, f"{owner} header needs a lone apostrophe line before ' Author:."))
    if not AUTHOR_LINE.match(lines[index]):
        problems.append((index, f"{owner} header must name its author as ' Author: <name>."))
    updated = UPDATED_LINE.match(lines[index + 1]) if index + 1 < len(lines) else None
    if not updated or not is_date(updated.group(1)):
        problems.append((min(index + 1, len(lines) - 1),
                         f"{owner} header needs ' Updated: YYYY-MM-DD, one valid date, right after ' Author:."))
    return problems


def procedure_header_findings(lines: list[str], opener_end: int, name: str) -> list[tuple[int, str]]:
    """Problems in the header that must follow the signature ending at line ``opener_end``."""
    owner = f"Procedure {name}"
    index = opener_end
    while index < len(lines) and not lines[index].strip():
        index += 1
    if index >= len(lines) or not lines[index].startswith("'"):
        # Report at the first line after the signature, which every reachable
        # alternative of a conditional signature shares.
        return [(min(index, len(lines) - 1), f"{owner} has no documentation header.")]
    shape = lines[index : index + 4]
    if (
        len(shape) < 4
        or shape[0].rstrip() != "'"
        or not BANNER_LINE.match(shape[1])
        or not shape[2].startswith("'")
        or BANNER_LINE.match(shape[2])
        or not BANNER_LINE.match(shape[3])
    ):
        return [
            (
                index,
                f"{owner} header must open with a lone apostrophe, a banner, "
                "a centered title and a banner.",
            )
        ]
    problems: list[tuple[int, str]] = []
    title_text = shape[2].rstrip()[1:]
    title = title_text.strip()
    lead = len(title_text) - len(title_text.lstrip())
    if not title or title != title.upper() or lead != (BANNER_WIDTH - 1 - len(title)) // 2:
        problems.append((index + 2, f"{owner} title must be UPPERCASE and centered."))
    problems.extend(field_findings(lines, index + 4, owner, procedure=True))
    return problems


def component_header_findings(path: str, lines: list[str]) -> list[dict[str, Any]]:
    """The component header that must follow the Attribute and Option lines."""

    def finding(index: int, message: str) -> dict[str, Any]:
        return {"path": path, "procedure": None, "line": index + 1, "message": message}

    vb_name = next((match.group(1) for line in lines if (match := VB_NAME.match(line))), None)
    first = next((index for index, line in enumerate(lines) if VB_NAME.match(line)), None)
    if vb_name is None or first is None:
        return [finding(0, "Component has no VB_Name attribute, so its header cannot be checked.")]
    index = first
    while index < len(lines) and (PREAMBLE.match(lines[index]) or not lines[index].strip()):
        index += 1
    if index < len(lines) and lines[index].rstrip() == "'":
        index += 1
    shape = lines[index : index + 3]
    title = COMPONENT_TITLE.match(shape[1]) if len(shape) == 3 else None
    if len(shape) < 3 or not BANNER_LINE.match(shape[0]) or not title or not BANNER_LINE.match(shape[2]):
        return [finding(index, "Component has no MODULE: or CLASS: header after its Attribute and Option lines.")]
    findings: list[dict[str, Any]] = []
    suffix = Path(path).suffix.casefold()
    document_module = any(PREDECLARED.match(line) for line in lines[first:index])
    allowed = {"CLASS", "MODULE"} if suffix == ".cls" and document_module else (
        {"CLASS"} if suffix == ".cls" else {"MODULE"}
    )
    if title.group(1) not in allowed:
        findings.append(finding(index + 1, f"Component header says {title.group(1)}: but the component is a "
                                f"{' or '.join(sorted(allowed))}."))
    if title.group(2) != vb_name:
        findings.append(finding(index + 1, f"Component header names {title.group(2)}, but VB_Name is {vb_name}."))
    findings.extend(
        finding(position, message)
        for position, message in field_findings(lines, index + 3, "Component", extra_fields=True)
    )
    return findings


def header_findings(path: str, text: str, sources: dict[str, str]) -> list[dict[str, Any]]:
    """Banner widths, the component header and every procedure header of one component.

    Procedures are found in each reachable conditional source, so a signature split
    by ``#If VBA7`` is checked once per opener line and its header is the first
    comment block after the active signature.
    """
    lines = text.splitlines()
    findings = banner_width_findings(path, lines) + component_header_findings(path, lines)
    seen: set[tuple[int, str]] = set()
    for source in sources.values():
        source_lines = source.splitlines()
        for _, end_line, code in logical_statements(source_lines):
            opener = PROC_OPEN.match(code)
            if not opener or " declare " in f" {code.casefold()} ":
                continue
            for index, message in procedure_header_findings(source_lines, end_line, opener.group(2)):
                if (index, message) in seen:
                    continue
                seen.add((index, message))
                findings.append(
                    {"path": path, "procedure": opener.group(2), "line": index + 1, "message": message}
                )
    return findings


def code_end(raw: str) -> int:
    """Where the code of one source line ends: at its comment or ``Rem``, else at its end.

    The boundary is found on a copy with string contents blanked, which keeps the
    line's length, so a trailing string literal stays part of the code."""
    masked: list[str] = []
    in_string = False
    for index, char in enumerate(raw):
        if char == '"':
            in_string = not in_string
        elif char == "'" and not in_string:
            return rem_end(raw, "".join(masked), index)
        masked.append(" " if in_string and char != '"' else char)
    return rem_end(raw, "".join(masked), len(raw))


def rem_end(raw: str, masked: str, end: int) -> int:
    """``end``, or earlier when the masked code holds a ``Rem`` comment."""
    if re.match(r"^\s*Rem(?:\s|$)", masked, re.IGNORECASE):
        return 0
    numbered = re.match(r"^(\s*\d+)\s+Rem(?:\s|$)", masked, re.IGNORECASE)
    if numbered:
        return numbered.end(1)
    inline = re.search(r":\s*Rem(?:\s|$)", masked, re.IGNORECASE)
    return inline.start() + 1 if inline else end


def normalized_code(raw: str) -> tuple[str, bool]:
    """One source line as comparable code, and whether it continues on the next line.

    Comments and Rem are removed; outside string literals, whitespace runs collapse
    to one space (none next to punctuation) and letters are case-folded. String
    literals are kept exactly, since their text is behaviour."""
    code = raw[: code_end(raw)]
    continued = bool(re.search(r"\s_\s*$", code))
    if continued:
        code = re.sub(r"\s_\s*$", " ", code)
    parts = re.split(r'("(?:[^"]|"")*"?)', code)
    out: list[str] = []
    for index, part in enumerate(parts):
        if index % 2:
            out.append(part)
            continue
        part = re.sub(r"\s+", " ", part.casefold())
        out.append(re.sub(r" ?([^\w ]) ?", r"\1", part))
    return "".join(out).strip(), continued


def updated_date(lines: list[str], opener_end: int) -> tuple[int, str] | None:
    """The date line and date of the header after the signature ending at ``opener_end``.

    The date is the ``' Updated:`` line, or, in a source from before #305, the text
    under the former ``' UPDATED`` field. Blank lines, conditional-compilation lines
    and the other signature of a ``#If VBA7`` pair may stand between the signature
    and its header."""
    index = opener_end
    while index < len(lines) and (not lines[index].strip() or lines[index].lstrip().startswith("#")
                                  or PROC_OPEN.match(strip_vba(lines[index]))):
        index += 1
    while index < len(lines) and lines[index].startswith("'"):
        signoff = UPDATED_LINE.match(lines[index])
        if signoff:
            return index, signoff.group(1)
        if lines[index].rstrip() == "' UPDATED" and index + 1 < len(lines):
            date = UPDATED_DATE.match(lines[index + 1])
            return (index + 1, date.group(1)) if date else None
        index += 1
    return None


LOCAL_DECLARATION = re.compile(r"^(?:dim|static|const) (.*)$")
STRING_LITERAL = re.compile(r'("(?:[^"]|"")*"?)')


def house_style_form(statements: list[str]) -> list[str]:
    """Statements with the house-style reformat undone, so a restyle compares equal.

    The vba-house-style reformat changes no behaviour, and keeps the date: it may
    rename locals, qualify library calls (``VBA.Len``), use the ``$`` string
    functions, name the ``Next`` counter, spell out the default ``ByRef``, replace
    ``""`` with ``vbNullString``, split ``:`` statements, release local objects
    with ``Set x = Nothing`` when nothing uses them afterwards, and add an empty
    ``Case Else`` or an ``Exit`` just before the procedure's ``End``.
    Each of these is mapped back to one canonical form here. Only names that
    ``Dim``, ``Static`` or ``Const`` declare in the procedure count as locals: a
    ``ReDim`` alone may resize a module-level array, so its target keeps its name."""
    names: list[str] = []
    for statement in statements[1:]:
        declaration = LOCAL_DECLARATION.match(statement)
        if declaration:
            for part in re.split(r",(?![^(]*\))", declaration.group(1)):
                found = re.match(r"(?:withevents )?([a-z_]\w*)", part.strip())
                if found and found.group(1) not in names:
                    names.append(found.group(1))
    canonical: list[str] = []
    for position, statement in enumerate(statements):
        pieces = STRING_LITERAL.split(statement)
        for index in range(0, len(pieces), 2):
            text = re.sub(r"\bvba\.", "", pieces[index])
            text = re.sub(r"\b([a-z]\w*)\$\(", r"\1(", text)
            text = re.sub(r"^next [a-z_]\w*$", "next", text)
            if position == 0:
                text = re.sub(r"([(,])(optional )?(?!byval |byref |paramarray )(?=[a-z_])", r"\1\2byref ", text)
            for number, local in enumerate(names):
                text = re.sub(r"(?<![\w.])" + re.escape(local) + r"\b", f"v{number}", text)
            pieces[index] = text
        for index in range(1, len(pieces), 2):
            if pieces[index] == '""':
                pieces[index] = "vbnullstring"
        canonical.append("".join(pieces))
    kept: list[str] = []
    for position, statement in enumerate(canonical):
        following = canonical[position + 1] if position + 1 < len(canonical) else ""
        released = re.fullmatch(r"set (v\d+)=nothing", statement)
        if released and redundant_release(released.group(1), canonical[position + 1 :]):
            continue
        if re.fullmatch(r"exit (sub|function|property)", statement) and \
                re.fullmatch(r"end (sub|function|property)", following):
            continue
        if statement == "case else" and following == "end select":
            continue
        kept.append(statement)
    return kept


def redundant_release(local: str, later: list[str]) -> bool:
    """Whether ``Set local = Nothing`` is cleanup: no later use and no loop closing after it."""
    for statement in later:
        if re.match(r"(?:next|loop|wend)\b", statement):
            return False
        if re.fullmatch(r"set v\d+=nothing", statement):
            continue
        if re.search(r"(?<![\w.])" + local + r"\b", "".join(STRING_LITERAL.split(statement)[::2])):
            return False
    return True


Fingerprint = tuple[str, str, "tuple[int, str] | None"]


def procedure_fingerprints(text: str) -> dict[str, list[Fingerprint]]:
    """Each procedure's definitions: name, comparable code, and Updated line and date.

    The key is the kind and name, case-folded (``property get value``). A second
    signature met before the End statement (a ``#If VBA7`` pair) belongs to the
    first; a whole second definition (``#If Mac`` / ``#Else`` implementations) is
    kept after the first, in source order."""
    lines = text.splitlines()
    procedures: dict[str, list[Fingerprint]] = {}
    current: tuple[str, str, int, tuple[int, str] | None] | None = None
    for start, end, code in logical_statements(lines):
        opener = PROC_OPEN.match(code)
        if opener and " declare " not in f" {code.casefold()} ":
            if current is None:
                key = " ".join(f"{opener.group(1)} {opener.group(2)}".casefold().split())
                current = (key, opener.group(2), start, updated_date(lines, end))
            continue
        if current is not None and PROC_CLOSE.match(code):
            key, name, first, updated = current
            statements: list[str] = []
            pending = ""
            for raw in lines[first - 1 : end]:
                piece, continued = normalized_code(raw)
                words = bool(pending and piece and re.match(r'[\w"][\w"]', pending[-1] + piece[0]))
                pending = pending + (" " if words else "") + piece
                if continued:
                    continue
                parts = STRING_LITERAL.split(pending)
                code_only = "".join(parts[::2])
                one_line_if = bool(re.match(r"if\b", code_only)) and not code_only.endswith("then")
                split = [""]
                for index, part in enumerate(parts):
                    chunks = [part] if index % 2 or one_line_if else re.split(r":(?!=)", part)
                    split[-1] += chunks[0]
                    split.extend(chunks[1:])
                statements.extend(item for item in split if item)
                pending = ""
            body = "\n".join(house_style_form(statements))
            procedures.setdefault(key, []).append((name, body, updated))
            current = None
    return procedures


def stale_header_findings(path: str, text: str, base_text: str, base: str) -> list[dict[str, Any]]:
    """Procedures whose code changed since ``base`` while Updated did not move forward."""
    findings: list[dict[str, Any]] = []
    before = procedure_fingerprints(base_text)
    for key, definitions in procedure_fingerprints(text).items():
        if key not in before:
            continue
        old_codes = [old_code for _, old_code, _ in before[key]]
        old_dates = [old[1] for _, _, old in before[key] if old is not None]
        for name, code, updated in definitions:
            if updated is None or code in old_codes or not old_dates or updated[1] > max(old_dates):
                continue
            findings.append({
                "path": path, "procedure": name, "line": updated[0] + 1,
                "message": (f"Procedure {name} changed since {base[:7]} but Updated stays {updated[1]}; "
                            "set it to the date of this change."),
            })
    return findings


def base_text(root: Path, base: str, relative: str) -> str | None:
    """The component at ``base``, or None when it did not exist there."""
    completed = git(root, "cat-file", "-e", f"{base}:{relative}")
    if completed.returncode != 0:
        return None
    shown = git(root, "show", f"{base}:{relative}")
    if shown.returncode != 0:
        raise RuntimeError(shown.stderr.decode("utf-8", errors="replace").strip())
    return shown.stdout.decode("cp1252")


def merge_base(root: Path, revision: str) -> str:
    """The merge base of ``revision`` and HEAD; a missing revision fails the gate."""
    completed = git(root, "merge-base", revision, "HEAD")
    if completed.returncode != 0 or not completed.stdout.strip():
        detail = completed.stderr.decode("utf-8", errors="replace").strip()
        raise RuntimeError(f"Cannot compute merge base for {revision!r} and HEAD: {detail or 'unknown Git error'}")
    return completed.stdout.decode("ascii").strip()


def run_check(root: Path, headers: bool = True, base: str | None = None) -> dict[str, Any]:
    paths = tracked_vba(root)
    findings: list[dict[str, Any]] = []
    compared = merge_base(root, base) if base else None
    procedure_count = 0
    for relative in paths:
        data = (root / relative).read_bytes()
        text = data.decode("cp1252")
        sources, conditional_findings = reachable_sources(relative, text)
        findings.extend(conditional_findings)
        for environment, source in sources.items():
            for finding in analyze_component(relative, source):
                findings.append({**finding, "environment": environment})
        if headers:
            findings.extend(header_findings(relative, text, sources))
        if compared:
            previous = base_text(root, compared, relative)
            if previous is not None:
                findings.extend(stale_header_findings(relative, text, previous, compared))
        procedure_count += sum(
            bool(PROC_OPEN.match(code))
            for _, _, code in logical_statements(text.splitlines())
            if " declare " not in f" {code.casefold()} "
        )
    return {
        "schema_version": 1,
        "tool": TOOL_NAME,
        "status": "pass" if not findings else "fail",
        "base": compared,
        "components": len(paths),
        "procedures": procedure_count,
        "findings": findings,
    }


def markdown_report(report: dict[str, Any]) -> str:
    lines = [
        "## Procedure structure and VBA jumps",
        "",
        f"- **Status:** {str(report['status']).upper()}",
        f"- **Components:** {report['components']}",
        f"- **Procedures:** {report['procedures']}",
        f"- **Stale Updated dates checked against:** {report.get('base') or 'not checked (no --base)'}",
        f"- **Findings:** {len(report['findings'])}",
    ]
    if report["findings"]:
        lines.extend(
            [
                "",
                "| Path | Procedure | Line | Target | Finding |",
                "| --- | --- | ---: | --- | --- |",
            ]
        )
        for item in report["findings"]:
            lines.append(
                "| {path} | {procedure} | {line} | {target} | {message} |".format(
                    path=str(item.get("path", "")).replace("|", "\\|"),
                    procedure=str(item.get("procedure") or "—").replace("|", "\\|"),
                    line=item.get("line", "—"),
                    target=str(item.get("target") or "—").replace("|", "\\|"),
                    message=str(item.get("message", "")).replace("|", "\\|"),
                )
            )
    return "\n".join(lines) + "\n"




def init_repo(root: Path, source: str) -> None:
    (root / "src").mkdir()
    (root / "src" / "Fixture.bas").write_bytes(source.replace("\n", "\r\n").encode("cp1252"))
    commands = (
        ("init", "-b", "main"),
        ("config", "user.name", "VBA Jump Self-Test"),
        ("config", "user.email", "vba-jump@example.invalid"),
        ("add", "src/Fixture.bas"),
    )
    for command in commands:
        completed = subprocess.run(
            ["git", "-C", str(root), *command],
            capture_output=True,
        )
        if completed.returncode != 0:
            raise RuntimeError(completed.stderr.decode("utf-8", errors="replace").strip())


def fixture_result(source: str, headers: bool = False) -> dict[str, Any]:
    with tempfile.TemporaryDirectory(prefix="vba-jump-") as temporary:
        root = Path(temporary)
        init_repo(root, source)
        return run_check(root, headers=headers)


BANNER = "'" + "-" * (BANNER_WIDTH - 1)


FIXTURE_AUTHOR = "Fixture Author"


def documented_fields(updated: str = "2026-12-14", extra: str = "", procedure: bool = False) -> str:
    """House fields as fixture text; ``extra`` goes between NOTES and UPDATED.

    A component gets the nine fields; a procedure (``procedure``) the first eight,
    then the Author and Updated lines."""
    body = [f"' {name}\n'   None" for name in PROCEDURE_FIELDS]
    if extra:
        body.append(extra.rstrip("\n"))
    if procedure:
        body.append(f"' Author: {FIXTURE_AUTHOR}\n' Updated: {updated}")
    else:
        body.append(f"' UPDATED\n'   {updated}")
    return "\n'\n".join(body) + "\n"


def documented_procedure(signature: str, title: str, statement: str = "    Exit Sub",
                         closer: str = "End Sub", updated: str = "2026-12-14") -> str:
    """A procedure with a house header, as fixture text."""
    lead = " " * ((BANNER_WIDTH - 1 - len(title)) // 2)
    blank = "" if signature.rstrip().endswith(")") and "_\n" in signature else "\n"
    return (
        f"{signature}\n{blank}'\n{BANNER}\n'{lead}{title}\n{BANNER}\n"
        f"{documented_fields(updated, procedure=True)}{BANNER}\n\n{statement}\n\n{closer}\n"
    )


def documented_component(*procedures: str, extra: str = "") -> str:
    """A standard module with a house component header, as fixture text."""
    return (
        'Attribute VB_Name = "Fixture"\nOption Explicit\n\n'
        f"'\n{BANNER}\n' MODULE: Fixture\n{BANNER}\n{documented_fields(extra=extra)}{BANNER}\n\n"
        + "\n".join(procedures)
    )


def stale_result(before: str, after: str) -> dict[str, Any]:
    """The report for ``after`` in the working tree against ``before`` committed as the base."""
    with tempfile.TemporaryDirectory(prefix="vba-jump-") as temporary:
        root = Path(temporary)
        init_repo(root, before)
        completed = git(root, "commit", "-q", "-m", "base")
        if completed.returncode != 0:
            raise RuntimeError(completed.stderr.decode("utf-8", errors="replace").strip())
        (root / "src" / "Fixture.bas").write_bytes(after.replace("\n", "\r\n").encode("cp1252"))
        return run_check(root, headers=False, base="HEAD")


STALE_BASE = """    Dim Total As Long
    Dim Index As Long
    Dim Box As Object
    For Index = 1 To 3
        Total = Total + Len("ab")
    Next
    Set Box = Nothing
    Select Case Total
        Case 1: Total = 2
    End Select
    If Total = 0 Then Total = Len("")"""
STALE_RESTYLED = """    'Declare the running total
        Dim RunningTotal    As Long     'Sum so far
        Dim Counter         As Long     'Loop counter
        Dim Holder          As Object   'Unused object
    'Add the length of the text three times
        For Counter = 1 To 3
            RunningTotal = RunningTotal + VBA.Len("ab")
        Next Counter
    'Release the object
        Set Holder = Nothing
    'Map the total
        Select Case RunningTotal
            Case 1
                RunningTotal = 2
            Case Else
        End Select
    'Default an empty total
        If RUNNINGTOTAL = 0 Then RunningTotal = VBA.Len(vbNullString)
        Exit Sub"""


def stale_fixtures() -> dict[str, tuple[str, str, str, str]]:
    """Stale-date fixtures as ``name: (expected status, phrase, base source, head source)``."""
    def component(statement: str, updated: str = "2026-12-14", signature: str = "Public Sub First(Value As Long)",
                  closer: str = "End Sub") -> str:
        return documented_component(documented_procedure(signature, "RUN THE FIRST STEP", statement,
                                                         closer, updated))

    base = component(STALE_BASE)
    block = "    If Value = 0 Then\n        Value = 1\n    End If\n    Value = 2"
    use = "    Dim Box As Object\n    Set Box = New Collection\n    Box.Add 1"
    changed = STALE_BASE.replace('Len("ab")', 'Len("abc")')
    split = "#If VBA7 Then\nPublic Function Handle() As LongPtr\n#Else\nPublic Function Handle() As Long\n#End If"

    def former(source: str) -> str:
        """``source`` with procedure dates in the UPDATED field used before #305."""
        return source.replace(f"' Author: {FIXTURE_AUTHOR}\n' Updated: 2026-12-14", "' UPDATED\n'   2026-12-14")

    def branches(windows: str) -> str:
        mac = documented_procedure("Public Sub First()", "RUN THE FIRST STEP", "    Beep", "End Sub", "2026-12-14")
        other = documented_procedure("Public Sub First()", "RUN THE FIRST STEP", windows, "End Sub", "2026-12-14")
        return documented_component(f"#If Mac Then\n{mac}#Else\n{other}#End If\n")

    return {
        "stale-unchanged": ("pass", "", base, base),
        "stale-restyled": ("pass", "", base, component(STALE_RESTYLED).replace(
            "Public Sub First(Value As Long)", "Public Sub First(ByRef Value As Long)")),
        "stale-changed": ("fail", "Procedure First changed since", base, component(changed)),
        "stale-dated": ("pass", "", base, component(changed, "2026-12-15")),
        "stale-backdated": ("fail", "Updated stays 2026-12-13", base, component(changed, "2026-12-13")),
        "stale-new-procedure": ("pass", "", base, base + documented_procedure("Public Sub Second()", "RUN IT")),
        "stale-byval": ("fail", "Procedure First changed", base, component(STALE_BASE).replace(
            "Public Sub First(Value As Long)", "Public Sub First(ByVal Value As Long)")),
        "stale-trailing-literal": ("fail", "Procedure First changed", component('    MsgBox "before"'),
                                   component('    MsgBox "after"')),
        "stale-assigned-literal": ("fail", "Procedure First changed", component('    Total = "before" \' note'),
                                   component('    Total = "after" \' note')),
        "stale-exit-in-block": ("fail", "Procedure First changed", component(block),
                                component(block.replace("        Value = 1", "        Value = 1\n        Exit Sub"))),
        "stale-release-before-use": ("fail", "Procedure First changed", component(use),
                                     component(use.replace("    Box.Add", "    Set Box = Nothing\n    Box.Add"))),
        "stale-release-in-loop": ("fail", "Procedure First changed", base,
                                  component(STALE_BASE.replace("    Next", "        Set Box = Nothing\n    Next"))),
        "stale-continued-literal": ("pass", "", component('    MsgBox "text"'),
                                    component('    MsgBox _\n        "text"')),
        "stale-one-line-if": ("fail", "Procedure First changed", component('    If x Then MsgBox "yes": MsgBox "tail"'),
                              component('    If x Then MsgBox "yes"\n    MsgBox "tail"')),
        "stale-conditional": ("fail", "Procedure First changed", component("#If Mac Then\n    Beep\n#End If"),
                              component("#If Win64 Then\n    Beep\n#End If")),
        "stale-release-state": ("fail", "Procedure First changed", base,
                                component(STALE_BASE + "\n    Set mState = Nothing")),
        "stale-early-exit": ("fail", "Procedure First changed", base,
                             component(STALE_BASE.replace("    Set Box", "    Exit Sub\n    Set Box"))),
        "stale-module-redim": ("fail", "Procedure First changed", component("    ReDim mFirst(3)"),
                               component("    ReDim mSecond(3)")),
        "stale-local-redim": ("pass", "", component("    Dim Items() As Long\n    ReDim Items(3)"),
                              component("    Dim Values() As Long\n    ReDim Values(3)")),
        "stale-second-definition": ("fail", "Procedure First changed", branches('    MsgBox "before"'),
                                    branches('    MsgBox "after"')),
        "stale-former-field-unchanged": ("pass", "", former(base), base),
        "stale-former-field-changed": ("fail", "Updated stays 2026-12-14", former(base), component(changed)),
        "stale-former-field-dated": ("pass", "", former(base), component(changed, "2026-12-15")),
        "stale-split-signature": ("fail", "Procedure Handle changed", component("    Handle = 0", signature=split,
                                                                                closer="End Function"),
                                  component("    Handle = 1", signature=split, closer="End Function")),
    }


def header_fixtures() -> dict[str, tuple[str, str, str]]:
    """Header fixtures as ``name: (expected status, phrase in a finding, source)``."""
    first = documented_procedure("Public Sub First()", "RUN THE FIRST STEP")
    split = documented_procedure(
        "#If VBA7 Then\nPublic Function Handle() As LongPtr\n#Else\n"
        "Public Function Handle() As Long\n#End If",
        "READ THE HANDLE",
        "    Handle = 0",
        "End Function",
    )
    multi = documented_procedure(
        "Private Sub Second( _\n    ByVal Value As Long)", "RUN THE SECOND STEP"
    )
    valid = documented_component(first, split, multi, extra="' HOW IT IS USED\n'   By the fixture\n")
    PROCEDURE_SIGNOFF = (f"' NOTES\n'   None\n'\n' Author: {FIXTURE_AUTHOR}\n' Updated: 2026-12-14\n"
                         f"{BANNER}\n\n    Exit Sub")
    return {
        "headers-valid": ("pass", "", valid),
        "header-missing": (
            "fail",
            "Procedure Third has no documentation header",
            valid + "\nPublic Sub Third()\n    Exit Sub\nEnd Sub\n",
        ),
        "header-field-missing": (
            "fail",
            "missing ERROR POLICY",
            valid.replace("' ERROR POLICY\n'   None\n'\n", "", 2),
        ),
        "header-field-order": (
            "fail",
            "fields out of order",
            valid.replace("' INPUTS\n'   None\n'\n' RETURNS", "' RETURNS\n'   None\n'\n' INPUTS", 1),
        ),
        "header-extra-before-notes": (
            "fail",
            "fields out of order",
            valid.replace("' NOTES\n", "' HISTORY\n'   Old\n'\n' NOTES\n", 1),
        ),
        "header-procedure-extra-field": (
            "fail",
            "Procedure First header fields are not the house fields in order (unexpected HISTORY)",
            valid.replace(
                PROCEDURE_SIGNOFF,
                "' NOTES\n'   None\n'\n' HISTORY\n'   Old\n'\n"
                + PROCEDURE_SIGNOFF.split("' NOTES\n'   None\n'\n", 1)[1],
                1,
            ),
        ),
        "header-field-empty": (
            "fail",
            "field NOTES is empty",
            valid.replace("' NOTES\n'   None\n", "' NOTES\n", 1),
        ),
        "header-date-invalid": (
            "fail",
            "Component header UPDATED must be one valid YYYY-MM-DD date",
            valid.replace("'   2026-12-14", "'   2026-13-01", 1),
        ),
        "procedure-date-invalid": (
            "fail",
            "Procedure First header needs ' Updated: YYYY-MM-DD, one valid date",
            valid.replace("' Updated: 2026-12-14", "' Updated: 2026-13-01", 1),
        ),
        "procedure-former-updated": (
            "fail",
            "Procedure First header ends with an UPDATED field",
            valid.replace(f"' Author: {FIXTURE_AUTHOR}\n' Updated: 2026-12-14", "' UPDATED\n'   2026-12-14", 1),
        ),
        "procedure-signoff-missing": (
            "fail",
            "Procedure First header must end with ' Author: <name> and ' Updated: YYYY-MM-DD",
            valid.replace(f"'\n' Author: {FIXTURE_AUTHOR}\n' Updated: 2026-12-14\n", "", 1),
        ),
        "procedure-author-empty": (
            "fail",
            "Procedure First header must name its author",
            valid.replace(f"' Author: {FIXTURE_AUTHOR}", "' Author:", 1),
        ),
        "procedure-updated-apart": (
            "fail",
            "Procedure First header needs ' Updated: YYYY-MM-DD, one valid date, right after ' Author:",
            valid.replace(f"' Author: {FIXTURE_AUTHOR}\n' Updated:", f"' Author: {FIXTURE_AUTHOR}\n'\n' Updated:", 1),
        ),
        "procedure-signoff-no-blank": (
            "fail",
            "Procedure First header needs a lone apostrophe line before ' Author:",
            valid.replace(f"'   None\n'\n' Author: {FIXTURE_AUTHOR}", f"'   None\n' Author: {FIXTURE_AUTHOR}", 1),
        ),
        "header-text-indent": (
            "fail",
            "indented three spaces",
            valid.replace("' PURPOSE\n'   None", "' PURPOSE\n' None here", 2),
        ),
        "header-not-closed": (
            "fail",
            "not closed by a banner",
            valid.replace(f"' Updated: 2026-12-14\n{BANNER}\n\n    Exit Sub",
                          "' Updated: 2026-12-14\n\n    Exit Sub", 1),
        ),
        "header-doubled-apostrophe": (
            "fail",
            "must open with a lone apostrophe",
            valid.replace("Public Sub First()\n\n'\n", "Public Sub First()\n\n'\n'\n", 1),
        ),
        "header-title-off-center": (
            "fail",
            "UPPERCASE and centered",
            valid.replace("'                              RUN THE FIRST STEP",
                          "'                             RUN THE FIRST STEP", 1),
        ),
        "header-title-lowercase": (
            "fail",
            "UPPERCASE and centered",
            valid.replace("RUN THE FIRST STEP", "Run the first step", 1),
        ),
        "banner-short": (
            "fail",
            "Banner is 79 columns wide, not 80",
            valid.replace(BANNER + "\n' MODULE", BANNER[:-1] + "\n' MODULE", 1),
        ),
        "banner-long": (
            "fail",
            "Banner is 81 columns wide, not 80",
            valid.replace(BANNER + "\n' MODULE", BANNER + "-\n' MODULE", 1),
        ),
        "component-header-missing": (
            "fail",
            "no MODULE: or CLASS: header",
            valid.replace("' MODULE: Fixture\n", "", 1),
        ),
        "component-name-mismatch": (
            "fail",
            "names Other, but VB_Name is Fixture",
            valid.replace("' MODULE: Fixture", "' MODULE: Other", 1),
        ),
        "component-kind-mismatch": (
            "fail",
            "says CLASS: but the component is a MODULE",
            valid.replace("' MODULE: Fixture", "' CLASS: Fixture", 1),
        ),
    }


def run_self_test() -> int:
    fixtures = {
        "valid-local": (
            "pass",
            '''Attribute VB_Name = "Fixture"
Option Explicit

Public Sub First( _
    ByVal Value As Long)
    On Error GoTo Handler
    GoSub Worker
    Resume 100
Worker:
    Return
100: Exit Sub
Handler:
    Resume Next
End Sub
''',
        ),
        "cross-procedure": (
            "fail",
            '''Attribute VB_Name = "Fixture"
Option Explicit

Public Sub First()
    GoTo Shared
End Sub

Public Sub Second()
Shared:
    Exit Sub
End Sub
''',
        ),
        "equivalent-separate": (
            "pass",
            '''Attribute VB_Name = "Fixture"
Option Explicit

Public Sub First()
Shared:
    Exit Sub
End Sub

Public Sub Second()
Shared:
    Exit Sub
End Sub
''',
        ),
        "duplicate-local": (
            "fail",
            '''Attribute VB_Name = "Fixture"
Option Explicit

Public Sub First()
Again:
Again:
    Exit Sub
End Sub
''',
        ),
        "numbered-label": (
            "pass",
            '''Attribute VB_Name = "Fixture"
Option Explicit

Public Sub First()
    GoTo 100
100 Exit Sub
End Sub
''',
        ),
        "special-error-controls": (
            "pass",
            '''Attribute VB_Name = "Fixture"
Option Explicit

Public Sub First()
    On Error GoTo 0
    On Error GoTo -1
    On Error Resume Next
    Resume Next
End Sub
''',
        ),
    }
    fixtures["quoted-jumps"] = ("pass", '''Public Sub First()
    Debug.Print "GoSub Missing", "GoTo Lost", "Resume Nowhere"
    Debug.Print "He said ""GoSub Missing""; it's text"
    Debug.Print "GoSub Missing" & _
        "Resume Lost"
    Debug.Print "GoSub Missing": GoSub Worker
    Exit Sub
Worker:
    Return
End Sub
''')
    fixtures["real-jump-after-string"] = ("fail", '''Public Sub First()
    Debug.Print "it's ""quoted""": GoSub Missing
End Sub
''')
    fixtures["matching-exits"] = ("pass", '''Public Function First() As Long
    If First = 0 Then Exit Function
    Debug.Print "Exit Sub": Exit Function
End Function

Public Property Get Second() As Long
    Exit Property
End Property

Public Sub Third()
    Dim Index As Long
    For Index = 1 To 2
        Exit For
    Next Index
    Do
        Exit Do
    Loop
    Exit Sub
End Sub
''')
    fixtures["inline-rem"] = ("pass", '''Public Function First() As Long
    First = 1: Rem Exit Sub is not used here
    First = 2:Rem GoTo Missing
    GoTo 10
10 Rem Exit Sub is not used here
20  rem GoTo Missing
End Function
''')
    fixtures["mismatched-end"] = ("fail", '''Public Sub First()
End Function
''')
    fixtures["mismatched-exit"] = ("fail", '''Public Function First() As Long
    If First = 0 Then Exit Sub
End Function
''')
    fixtures["unclosed-before-next"] = ("fail", '''Public Sub First()
Public Sub Second()
End Sub
''')
    failures: list[str] = []
    for name, (expected, source) in fixtures.items():
        report = fixture_result(source)
        if report["status"] != expected:
            failures.append(
                f"{name}: expected {expected}, got {report['status']} "
                f"({report['findings']})"
            )

    cross = fixture_result(fixtures["cross-procedure"][1])
    if not any(
        item.get("procedure") == "First" and item.get("target") == "Shared"
        for item in cross["findings"]
    ):
        failures.append("cross-procedure: diagnostic did not name First and Shared")

    duplicate = fixture_result(fixtures["duplicate-local"][1])
    if not any(
        "first defined at line" in item.get("message", "")
        for item in duplicate["findings"]
    ):
        failures.append("duplicate-local: diagnostic did not identify prior definition")

    for name, phrase in (("mismatched-end", "End Function closes Sub First"),
                         ("mismatched-exit", "Exit Sub inside Function First"),
                         ("unclosed-before-next", "has no closing statement before Second")):
        if not any(phrase in item.get("message", "") for item in fixture_result(fixtures[name][1])["findings"]):
            failures.append(f"{name}: diagnostic did not say '{phrase}'")

    for name, (expected, phrase, source) in header_fixtures().items():
        report = fixture_result(source, headers=True)
        if report["status"] != expected:
            failures.append(f"{name}: expected {expected}, got {report['status']} ({report['findings']})")
        elif phrase and not any(phrase in item.get("message", "") for item in report["findings"]):
            failures.append(f"{name}: no finding said '{phrase}' ({report['findings']})")

    for name, (expected, phrase, before, after) in stale_fixtures().items():
        report = stale_result(before, after)
        if report["status"] != expected:
            failures.append(f"{name}: expected {expected}, got {report['status']} ({report['findings']})")
        elif phrase and not any(phrase in item.get("message", "") for item in report["findings"]):
            failures.append(f"{name}: no finding said '{phrase}' ({report['findings']})")
        elif expected == "fail" and len(report["findings"]) != 1:
            failures.append(f"{name}: expected one finding, got {report['findings']}")

    if failures:
        for failure in failures:
            print(f"[FAIL] {failure}")
        print(f"SELF-TEST FAIL: {len(failures)} failure(s).")
        return 1
    print(
        "SELF-TEST PASS: procedure End and Exit kinds, unclosed procedures, inline Rem comments, "
        "local handlers, GoSub/Resume, cross-procedure rejection, "
        "same-name separate procedures, duplicate labels, numbered labels, "
        "continuations, quoted jump text, real jumps after strings, special error controls, "
        "and component and procedure headers (missing, fields, order, procedure extra field, empty, "
        "date, former UPDATED in a procedure, Author and Updated lines, indent, "
        "closing banner, title, banner width, name and kind) and stale Updated dates (unchanged, "
        "house-style restyle, changed, dated, backdated, new procedure, ByVal, trailing and assigned "
        "literals, continued literal, one-line If, Exit in a block, release before a use or in a loop, "
        "conditional compilation, "
        "module state released, early Exit, split signature, module-level and local ReDim, "
        "second conditional definition, base with the former UPDATED field) passed."
    )
    return 0




def main(argv: list[str] | None = None) -> int:
    options = parse_report_args(sys.argv[1:] if argv is None else argv, base=True)
    return run_gate(
        options,
        build=lambda: run_check(options.root, base=options.base),
        markdown=markdown_report,
        errors=(OSError, UnicodeError, RuntimeError, subprocess.SubprocessError),
        self_test=run_self_test,
        self_test_error_prefix="SELF-TEST ERROR",
    )

if __name__ == "__main__":
    raise SystemExit(main())
