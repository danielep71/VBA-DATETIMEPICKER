#!/usr/bin/env python3
"""Check the dependency rules between the production standard modules (#24).

Two rules, read from the tracked source without running Office:

- The private standard modules under ``src/modules`` form an acyclic graph.
  A module depends on another when it names one of that module's public
  declarations. The facade is left out of the graph: it delegates to every
  module, and a module may name only its public enums, enum members, types
  and constants. Naming a facade procedure is a call back through the facade
  and is reported. Forms, classes and document modules are the UI and event
  layer: they call the modules and are called back, so they are not part of
  the graph.
- A public module-level variable of a production standard module is written
  only by that module. Other production components read it and change it
  through the owner's procedures.
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any

from _gatelib import parse_report_args, run_gate, tracked_files
from check_vba_conditionals import strip_vba

MANIFEST = "src/public-surface.json"
MODULES = "src/modules/"
PRODUCTION = ("src/modules/", "src/classes/", "src/forms/", "src/addin/",
              "src/starter/")
SUFFIXES = (".bas", ".cls", ".frm")

# A standard-module Sub, Function, Property, Declare, Enum or Type without a
# visibility keyword is Public in VBA; a module-level Const without one is Private.
DECLARATION = re.compile(
    r"^\s*(?:(?:(?:Public|Global)\s+)?(?:Static\s+)?"
    r"(?:(?:Declare\s+(?:PtrSafe\s+)?)?(?P<proc>Sub|Function)|(?P<prop>Property)\s+(?:Get|Let|Set)"
    r"|(?P<block>Enum|Type))|(?:Public|Global)\s+(?P<const>Const))\s+(?P<name>\w+)", re.I)
VARIABLE = re.compile(r"^\s*(?:Public|Global)\s+(?!Sub\b|Function\b|Property\b|Const\b|Enum\b"
                      r"|Type\b|Declare\b|Event\b)(?:WithEvents\s+)?(\w+)", re.I)
LOCAL = re.compile(r"\b(?:Dim|Static|Const|ByVal|ByRef|Optional|ParamArray|Private)\s+"
                   r"(?:Preserve\s+|Const\s+|WithEvents\s+)?(\w+)", re.I)
LIST_ITEM = re.compile(r",\s*(?:ByVal\s+|ByRef\s+|Optional\s+)?(\w+)(?:\s*\([^)]*\))?\s+As\b", re.I)
# A name followed by := is a named-argument label, not a reference.
TOKEN = re.compile(r"(?<![\w.])(?:(\w+)\.)?([A-Za-z]\w*)(?!\w|\s*:=)")
STATEMENT_START = re.compile(r"(?:^|:|\bThen\b|\bElse\b)\s*(?:Set\s+|Let\s+|For\s+)?"
                             r"(?:(\w+)\.)?(\w+)\s*(?:\([^)]*\)\s*)?=(?!=)", re.I)
KEYWORD_WRITE = re.compile(r"(?:^|:|\bThen\b|\bElse\b)\s*(?:For\s+Each|ReDim(?:\s+Preserve)?|Erase)\s+"
                           r"(?:(\w+)\.)?(\w+)", re.I)
CONTINUATION = re.compile(r"(?:^|\s)_\s*$")
PRIVATE_DECLARATION = re.compile(r"^\s*(?:Private\s+)?(?:Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)"
                                 r"|Const|Enum|Type)\s+(\w+)", re.I)


def code_lines(text: str) -> list[str]:
    """The component's logical code lines: no Attribute lines, comments or string contents.

    A statement continued with `` _`` is joined onto its first line and the
    continuation lines are blanked. A form's designer block (VERSION ... the
    first Attribute line) is blanked too, so list positions stay the file's
    line numbers."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if lines and lines[0].startswith("VERSION "):
        first = next((i for i, line in enumerate(lines) if line.startswith("Attribute ")), len(lines))
        lines = [""] * first + lines[first:]
    result = []
    for line in lines:
        if line.startswith("Attribute "):
            result.append("")
            continue
        result.append(re.sub(r'"(?:[^"]|"")*"', '""', strip_vba(line)))
    start: int | None = None
    for index, line in enumerate(result):
        if start is not None:
            result[start] += " " + line
            result[index] = ""
        else:
            start = index
        if CONTINUATION.search(result[start]):
            result[start] = CONTINUATION.sub("", result[start])
        else:
            start = None
    return result


def component_name(path: str) -> str:
    return Path(path).stem


def declaration_kind(match: re.Match[str]) -> str:
    return next(value for value in (match["proc"], match["prop"], match["block"], match["const"])
                if value).capitalize()


def declarations(lines: list[str]) -> tuple[dict[str, str], set[str]]:
    """Public declarations by name (value: kind) and the public module-level variables."""
    found: dict[str, str] = {}
    variables: set[str] = set()
    depth = 0
    in_enum = False
    for line in lines:
        if re.match(r"^\s*(?:Public\s+|Private\s+|Friend\s+|Global\s+|Static\s+)*"
                    r"(?:Sub|Function|Property)\s", line, re.I):
            match = DECLARATION.match(line)
            if match:
                found[match["name"].casefold()] = declaration_kind(match)
            depth += 1
            continue
        if re.match(r"^\s*End\s+(?:Sub|Function|Property)\b", line, re.I):
            depth = max(0, depth - 1)
            continue
        if depth:
            continue
        if in_enum:
            if re.match(r"^\s*End\s+Enum\b", line, re.I):
                in_enum = False
            else:
                member = re.match(r"^\s*([A-Za-z]\w*)\s*(?:=|$)", line)
                if member:
                    found.setdefault(member.group(1).casefold(), "EnumMember")
            continue
        match = DECLARATION.match(line)
        if match:
            kind = declaration_kind(match)
            found[match["name"].casefold()] = kind
            if kind == "Enum":
                in_enum = True
            continue
        variable = VARIABLE.match(line)
        if variable:
            for name in [variable.group(1), *LIST_ITEM.findall(line)]:
                found[name.casefold()] = "Variable"
                variables.add(name.casefold())
    return found, variables


PROCEDURE_START = re.compile(r"^\s*(?:(?:Public|Private|Friend|Global|Static)\s+)*"
                             r"(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)", re.I)
PROCEDURE_END = re.compile(r"^\s*End\s+(?:Sub|Function|Property)\b", re.I)


def local_names(lines: list[str]) -> set[str]:
    """Names the given lines declare for themselves: locals, parameters and private members."""
    names: set[str] = set()
    for line in lines:
        names.update(name.casefold() for name in LOCAL.findall(line))
        if re.search(r"\b(?:Dim|Static|ByVal|ByRef|Optional|Private|Sub|Function|Property)\b", line, re.I):
            names.update(name.casefold() for name in LIST_ITEM.findall(line))
        signature = re.match(r"^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Sub|Function|Property\s+\w+)"
                             r"\s+\w+\s*\(([^)]*)", line, re.I)
        if signature:
            names.update(name.casefold() for name in re.findall(
                r"(?:^|,)\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+)?(?:ParamArray\s+)?(\w+)",
                signature.group(1), re.I))
    return names


def component_names(lines: list[str], module_level: list[str]) -> set[str]:
    """Names declared for the whole component whatever their visibility.

    Every procedure name, and the constants, enums, enum members, types and
    Declare statements at module level: a reference to one of them is a
    reference to this component, never to another module's public name."""
    names = {match.group(1).casefold() for line in lines
             if (match := PROCEDURE_START.match(line))}
    in_enum = False
    for line in module_level:
        if in_enum:
            if re.match(r"^\s*End\s+Enum\b", line, re.I):
                in_enum = False
            elif member := re.match(r"^\s*([A-Za-z]\w*)\s*(?:=|$)", line):
                names.add(member.group(1).casefold())
            continue
        match = PRIVATE_DECLARATION.match(line)
        if match:
            names.add(match.group(1).casefold())
            in_enum = bool(re.match(r"^\s*(?:Private\s+)?Enum\b", line, re.I))
    return names


def scoped_names(lines: list[str]) -> list[set[str]]:
    """For each line, the names declared in its scope: the module level plus its procedure.

    A parameter, Dim, Static or Const inside a procedure shadows a name only in
    that procedure; a module-level Private or Dim declaration shadows it in the
    whole component."""
    spans: list[tuple[int, int]] = []
    start: int | None = None
    for index, line in enumerate(lines):
        if start is None and PROCEDURE_START.match(line):
            start = index
        elif start is not None and PROCEDURE_END.match(line):
            spans.append((start, index))
            start = None
    if start is not None:
        spans.append((start, len(lines) - 1))
    inside = {index for first, last in spans for index in range(first, last + 1)}
    outside = [line for index, line in enumerate(lines) if index not in inside]
    module_level = local_names(outside) | component_names(lines, outside)
    scopes = [module_level] * len(lines)
    for first, last in spans:
        procedure = module_level | local_names(lines[first:last + 1])
        for index in range(first, last + 1):
            scopes[index] = procedure
    return scopes


def reference_lines(lines: list[str]) -> list[str]:
    """The lines to scan for references: a Type field or Enum member name is dropped.

    Inside a Type or Enum block the leading identifier declares a field or a
    member, so only the rest of the line (array bounds, the type after As, the
    value after =) can name another module's declaration."""
    result: list[str] = []
    block: str | None = None
    for line in lines:
        if block is not None:
            if re.match(rf"^\s*End\s+{block}\b", line, re.I):
                block = None
                result.append(line)
            else:
                result.append(re.sub(r"^\s*[A-Za-z]\w*", "", line))
            continue
        opening = re.match(r"^\s*(?:(?:Public|Private|Global)\s+)?(Type|Enum)\s+\w+", line, re.I)
        if opening:
            block = opening.group(1)
        result.append(line)
    return result


def cycles(graph: dict[str, set[str]]) -> list[list[str]]:
    """Strongly connected components with more than one module, or a self-loop (Tarjan)."""
    index: dict[str, int] = {}
    low: dict[str, int] = {}
    stack: list[str] = []
    on_stack: set[str] = set()
    found: list[list[str]] = []

    def visit(node: str) -> None:
        index[node] = low[node] = len(index)
        stack.append(node)
        on_stack.add(node)
        for target in sorted(graph.get(node, ())):
            if target not in index:
                visit(target)
                low[node] = min(low[node], low[target])
            elif target in on_stack:
                low[node] = min(low[node], index[target])
        if low[node] == index[node]:
            component = []
            while True:
                member = stack.pop()
                on_stack.discard(member)
                component.append(member)
                if member == node:
                    break
            if len(component) > 1:
                found.append(sorted(component))

    for node in sorted(graph):
        if node not in index:
            visit(node)
    return sorted(found)


def analyze(files: dict[str, str], facade: str) -> dict[str, Any]:
    """Apply both rules to the production components in ``files`` (path -> text)."""
    lines = {path: code_lines(text) for path, text in files.items()}
    modules = sorted(p for p in files if p.startswith(MODULES) and p.endswith(".bas"))
    names = {path: component_name(path) for path in files}
    owners: dict[str, list[tuple[str, str]]] = {}
    variables: dict[str, list[str]] = {}
    for path in modules:
        found, module_variables = declarations(lines[path])
        for name, kind in found.items():
            owners.setdefault(name, []).append((path, kind))
        for name in module_variables:
            variables.setdefault(name, []).append(path)
    findings: list[str] = []
    graph: dict[str, set[str]] = {names[p]: set() for p in modules if p != facade}
    evidence: dict[tuple[str, str], str] = {}
    by_name = {names[p].casefold(): p for p in modules}
    for path in modules:
        if path == facade:
            continue
        declared = set(declarations(lines[path])[0])
        scopes = scoped_names(lines[path])
        for number, line in enumerate(reference_lines(lines[path]), start=1):
            own = declared | scopes[number - 1]
            for qualifier, token in TOKEN.findall(line):
                target_path = by_name.get(qualifier.casefold()) if qualifier else None
                if qualifier and target_path is None:
                    # Not a module name: the qualifier itself (an enum, type or
                    # variable name) is the reference; the member after it is not.
                    token, qualifier = qualifier, ""
                key = token.casefold()
                if target_path is not None:
                    candidates = [(p, k) for p, k in owners.get(key, []) if p == target_path]
                else:
                    if key in own:
                        continue
                    candidates = [(p, k) for p, k in owners.get(key, []) if p != path]
                if len(candidates) != 1:
                    continue
                target, kind = candidates[0]
                if target == path:
                    continue
                if target == facade:
                    if kind in ("Sub", "Function", "Property"):
                        findings.append(f"{path}:{number}: {names[path]} calls the facade procedure "
                                        f"{token}; call its private implementation instead")
                    continue
                edge = (names[path], names[target])
                graph[edge[0]].add(edge[1])
                evidence.setdefault(edge, f"{path}:{number} {token}")
    for component in cycles(graph):
        members = set(component)
        links = sorted(f"{a} -> {b} ({evidence[(a, b)]})" for a in component for b in graph[a]
                       if b in members)
        findings.append("Module dependency cycle: " + ", ".join(component) + "; edges: " + "; ".join(links))
    for path in sorted(files):
        own = set(declarations(lines[path])[0]) if path in modules else set()
        scopes = scoped_names(lines[path])
        for number, line in enumerate(lines[path], start=1):
            locals_ = scopes[number - 1]
            for qualifier, token in STATEMENT_START.findall(line) + KEYWORD_WRITE.findall(line):
                key = token.casefold()
                declaring = variables.get(key, [])
                if qualifier:
                    declaring = [p for p in declaring if names[p].casefold() == qualifier.casefold()]
                elif key in own or key in locals_:
                    continue
                for owner in declaring:
                    if owner == path:
                        continue
                    findings.append(f"{path}:{number}: {names[path]} writes {token}, which "
                                    f"{names[owner]} owns; change it through a procedure of {names[owner]}")
    return {"schema_version": 1, "status": "fail" if findings else "pass",
            "modules": len(modules),
            "dependencies": {module: sorted(targets) for module, targets in sorted(graph.items())},
            "findings": findings}


def run_check(root: Path) -> dict[str, Any]:
    manifest = json.loads((root / MANIFEST).read_text(encoding="utf-8"))
    facade = manifest.get("facade")
    if not isinstance(facade, str):
        raise ValueError(f"{MANIFEST} has no facade path")
    paths = sorted(p for p in tracked_files(root)
                   if p.startswith(PRODUCTION) and p.endswith(SUFFIXES))
    if facade not in paths:
        raise ValueError(f"The facade {facade} is not a tracked production module")
    files = {p: (root / p).read_bytes().decode("cp1252") for p in paths}
    return analyze(files, facade)


def markdown(report: dict[str, Any]) -> str:
    status = str(report["status"]).upper()
    findings = "\n".join(str(finding) for finding in report["findings"])
    return f"Module dependencies: {status} ({report['modules']} standard modules)\n{findings}"


def main() -> int:
    options = parse_report_args(sys.argv[1:], description=__doc__)
    return run_gate(options, build=lambda: run_check(options.root), markdown=markdown,
                    errors=(OSError, RuntimeError, ValueError, json.JSONDecodeError))


if __name__ == "__main__":
    raise SystemExit(main())
