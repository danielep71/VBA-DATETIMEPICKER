#!/usr/bin/env python3
"""Stamp a built Office package with the build's identity (#16).

Adds docProps/custom.xml with three custom document properties:

    DateTimePicker.SourceCommit   the full commit the package was built from
    DateTimePicker.Version        VERSION at that commit
    DateTimePicker.BuildTime      the build time, UTC, YYYY-MM-DDTHH:MM:SSZ

with the root relationship and the content type the part needs. Excel shows
them under File > Info > Properties > Advanced Properties > Custom. They are a
diagnostic convenience only: the release manifest's SHA-256 binds the published
bytes, and tools/check_release.py checks that each package's stamp names the
release commit and version.

The tool fails closed. It refuses a package that already has custom document
properties (a fresh build has none; existing ones are not evidence of this
build), and verifies the stamped package before it replaces the original.
Every other entry is copied unchanged, in the same order; the new part is added
at the end with a fixed timestamp.

Usage:
    python tools/stamp_package.py --package <file.xlam> --commit <sha> --version <x.y.z> [--report <file.json>]
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
import zipfile
from datetime import UTC, datetime
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

from build_ribbon_package import (
    CONTENT_TYPES,
    ENTRY_TIME,
    RELS_NAMESPACE,
    ROOT_RELS,
    TYPES_NAMESPACE,
    PackageError,
    insert_before_closing,
    parse_xml,
    sha256,
)

CUSTOM_PART = "docProps/custom.xml"
CUSTOM_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
CUSTOM_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
CUSTOM_NAMESPACE = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
VT_NAMESPACE = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
# The format identifier Office uses for user-defined custom properties.
FMTID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
RELATIONSHIP_ID = "rIdDateTimePickerBuild"
COMMIT = "DateTimePicker.SourceCommit"
VERSION = "DateTimePicker.Version"
BUILD_TIME = "DateTimePicker.BuildTime"
FORMATS = {COMMIT: r"[0-9a-f]{40}", VERSION: r"\d+\.\d+\.\d+", BUILD_TIME: r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z"}


def custom_part(values: dict[str, str]) -> bytes:
    """docProps/custom.xml with the stamp properties, in a fixed order."""
    properties = "".join(
        f'<property fmtid="{FMTID}" pid="{pid}" name="{name}"><vt:lpwstr>{escape(values[name])}</vt:lpwstr>'
        "</property>"
        for pid, name in enumerate(FORMATS, start=2))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            f'<Properties xmlns="{CUSTOM_NAMESPACE}" xmlns:vt="{VT_NAMESPACE}">{properties}</Properties>'
            ).encode()


def check_values(values: dict[str, str]) -> None:
    for name, pattern in FORMATS.items():
        if not re.fullmatch(pattern, values.get(name, "")):
            raise PackageError(f"{name} {values.get(name)!r} does not match {pattern}")


def read_stamp(package: Path) -> dict[str, str]:
    """The stamp of a package: the three properties, or a PackageError naming what is wrong."""
    try:
        with zipfile.ZipFile(package) as archive:
            names = set(archive.namelist())
            if CUSTOM_PART not in names:
                raise PackageError(f"{package.name} has no {CUSTOM_PART}")
            properties = parse_xml(archive.read(CUSTOM_PART), CUSTOM_PART)
            relationships = parse_xml(archive.read(ROOT_RELS), ROOT_RELS)
            types = parse_xml(archive.read(CONTENT_TYPES), CONTENT_TYPES)
    except (OSError, KeyError, zipfile.BadZipFile) as error:
        raise PackageError(f"{package.name}: cannot be read as a package ({error})") from error
    linked = [r for r in relationships.iter(f"{{{RELS_NAMESPACE}}}Relationship")
              if r.get("Type") == CUSTOM_REL_TYPE]
    if len(linked) != 1 or (linked[0].get("Target") or "").lstrip("/") != CUSTOM_PART:
        raise PackageError(f"{package.name}: {ROOT_RELS} needs one custom-properties relationship to {CUSTOM_PART}")
    overrides = {o.get("PartName"): o.get("ContentType") for o in types.iter(f"{{{TYPES_NAMESPACE}}}Override")}
    if overrides.get("/" + CUSTOM_PART) != CUSTOM_CONTENT_TYPE:
        raise PackageError(f"{package.name}: {CONTENT_TYPES} has no {CUSTOM_CONTENT_TYPE} override for {CUSTOM_PART}")
    values: dict[str, str] = {}
    for prop in properties.iter(f"{{{CUSTOM_NAMESPACE}}}property"):
        name = prop.get("name") or ""
        if name in values:
            raise PackageError(f"{package.name}: {name} is repeated")
        text = prop.find(f"{{{VT_NAMESPACE}}}lpwstr")
        values[name] = (text.text or "") if text is not None else ""
    if set(values) != set(FORMATS):
        raise PackageError(f"{package.name}: custom properties {sorted(values)} are not {sorted(FORMATS)}")
    check_values(values)
    return values


def add_relationship(data: bytes) -> bytes:
    relationships = parse_xml(data, ROOT_RELS)
    for relationship in relationships.iter(f"{{{RELS_NAMESPACE}}}Relationship"):
        if relationship.get("Type") == CUSTOM_REL_TYPE:
            raise PackageError("The package already has custom document properties; build a fresh package")
        if relationship.get("Id") == RELATIONSHIP_ID:
            raise PackageError(f"{ROOT_RELS} already uses the Id {RELATIONSHIP_ID}")
    element = f'<Relationship Id="{RELATIONSHIP_ID}" Type="{CUSTOM_REL_TYPE}" Target="{CUSTOM_PART}"/>'
    updated = insert_before_closing(data.decode("utf-8-sig"), "</Relationships>", element, ROOT_RELS).encode("utf-8")
    parse_xml(updated, ROOT_RELS)
    return updated


def add_content_type(data: bytes) -> bytes:
    types = parse_xml(data, CONTENT_TYPES)
    if any(o.get("PartName") == "/" + CUSTOM_PART for o in types.iter(f"{{{TYPES_NAMESPACE}}}Override")):
        raise PackageError(f"{CONTENT_TYPES} already declares {CUSTOM_PART}; build a fresh package")
    element = f'<Override PartName="/{CUSTOM_PART}" ContentType="{CUSTOM_CONTENT_TYPE}"/>'
    updated = insert_before_closing(data.decode("utf-8-sig"), "</Types>", element, CONTENT_TYPES).encode("utf-8")
    parse_xml(updated, CONTENT_TYPES)
    return updated


def stamp(package: Path, values: dict[str, str]) -> dict[str, Any]:
    """Stamp package in place and return what was done."""
    check_values(values)
    if not zipfile.is_zipfile(package):
        raise PackageError(f"{package.name} is not an Office Open XML package")
    with zipfile.ZipFile(package) as source:
        # writestr() moves a ZipInfo's offset to the new archive, so every
        # payload is read before anything is written.
        entries = source.infolist()
        payloads = {entry.filename: source.read(entry.filename) for entry in entries}
        names = {entry.filename for entry in entries}
        if CUSTOM_PART in names:
            raise PackageError(f"The package already has {CUSTOM_PART}; build a fresh package")
        for required in (ROOT_RELS, CONTENT_TYPES):
            if required not in names:
                raise PackageError(f"The package has no {required}")
        root_rels = add_relationship(payloads[ROOT_RELS])
        content_types = add_content_type(payloads[CONTENT_TYPES])
        part = custom_part(values)
        handle, temporary = tempfile.mkstemp(prefix=package.name + ".", suffix=".tmp", dir=package.parent)
        os.close(handle)
        try:
            with zipfile.ZipFile(temporary, "w") as target:
                for entry in entries:
                    if entry.filename == ROOT_RELS:
                        payload = root_rels
                    elif entry.filename == CONTENT_TYPES:
                        payload = content_types
                    else:
                        payload = payloads[entry.filename]
                    target.writestr(entry, payload)
                info = zipfile.ZipInfo(CUSTOM_PART, date_time=ENTRY_TIME)
                info.compress_type = zipfile.ZIP_DEFLATED
                target.writestr(info, part)
            with zipfile.ZipFile(temporary) as stamped:
                changed = [entry.filename for entry in entries
                           if entry.filename not in (ROOT_RELS, CONTENT_TYPES)
                           and stamped.read(entry.filename) != payloads[entry.filename]]
            if changed:
                raise PackageError("Stamping changed other parts: " + ", ".join(changed))
            if read_stamp(Path(temporary)) != values:
                raise PackageError("The stamped package does not read back the stamp")
        except BaseException:
            os.unlink(temporary)
            raise
    os.replace(temporary, package)
    return {"package": package.name, "part": CUSTOM_PART, "bytes": len(part), "sha256": sha256(part),
            "properties": values}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=(__doc__ or "").split("\n\n")[0])
    parser.add_argument("--package", type=Path, required=True, help="built .xlam or .xlsm, changed in place")
    parser.add_argument("--commit", required=True, help="full commit the package was built from")
    parser.add_argument("--version", required=True, help="VERSION at that commit")
    parser.add_argument("--build-time", help="UTC build time, YYYY-MM-DDTHH:MM:SSZ (default: now)")
    parser.add_argument("--report", type=Path, help="write what was stamped as JSON")
    options = parser.parse_args(argv)
    build_time = options.build_time or datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    try:
        report = stamp(options.package, {COMMIT: options.commit, VERSION: options.version, BUILD_TIME: build_time})
    except (PackageError, OSError, zipfile.BadZipFile) as error:
        print(f"FAIL - {error}", file=sys.stderr)
        return 1
    if options.report is not None:
        options.report.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    for name, value in report["properties"].items():
        print(f"{name} = {value}")
    print(f"PASS - {CUSTOM_PART} added and verified")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
