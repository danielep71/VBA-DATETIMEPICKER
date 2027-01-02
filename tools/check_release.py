#!/usr/bin/env python3
"""Validate a DateTimePicker evidence record and exact local package hashes.

This checks consistency of maintainer assertions, not their authenticity. It
does not run Excel, build packages, publish releases, or close milestones. It
also refuses a package that still carries build-machine metadata (save folder,
author, sensitivity label, document-library or printer data; #221).

From v1.3.0 a release also needs its release-manifest.json (#16): the SHA-256
of every build and test input at the candidate commit, of the Ribbon parts
inside both packages, and of every published file, release-evidence.json
included. The validator recomputes the whole manifest and refuses any
difference, and requires each package's build stamp (tools/stamp_package.py)
to name the release commit and version.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import zipfile
from pathlib import Path
from typing import Any, cast

from _gatelib import git_bytes, git_text, write_json
from build_ribbon_package import PackageError
from sanitize_package import SanitizeError, check_package
from stamp_package import COMMIT, VERSION, read_stamp

MANUAL = ("provider-ownership", "clock-lifecycle", "grid-ownership",
          "application-state", "packaged-entry-paths", "ribbon-image-provenance")
STATIC_CHECKS = {"tool-tests", "check_vba_conditionals-fixtures", "check_vba_jumps-fixtures",
                 "check_committed_whitespace-fixtures", "check_source", "check_public_surface",
                 "check_module_deps",
                 "check_vba_conditionals", "check_vba_jumps", "check_committed_whitespace", "check_markdown_links",
                 "labels-sync", "labels-drift"}

# release-manifest.json (#16); RELEASING.md "Release manifest" documents the format.
MANIFEST = "release-manifest.json"
EVIDENCE = "release-evidence.json"
MANIFEST_SCHEMA = 1
MANIFEST_SINCE = (1, 3, 0)
HASH_ALGORITHM = "sha256"
RELEASE_CONFIGURATION = "packaged-hosts"  # tools/vba-projects.json, built by tools/Build-Addin.ps1
PROJECTS = "tools/vba-projects.json"
# The starter workbook (#338) holds production source alone: it cannot run the regression packs, so its
# record carries the automated package checks of tools/Build-Addin.ps1 -Starter instead.
STARTER = "starter"
STARTER_CONFIGURATION = "starter"
STARTER_SINCE = (1, 4, 0)
STARTER_CHECKS = ("starts_on_open", "opens_on_start", "macros_run", "picker_opens", "picker_closes", "stops_on_close")
ROLES = {"xlam": "addin", "xlsm": "demo", STARTER: "starter"}  # "host" of a package record -> manifest role
PACK_ENVIRONMENT = ("excel", "windows", "bitness", "scaling", "monitors", "load_mode", "other_addins")
STARTER_ENVIRONMENT = ("excel", "windows", "bitness", "load_mode")
# Every tracked file under these paths is a build or test input of the packages.
INPUT_PATHS = (".gitattributes", "VERSION", "src", "demo", "test", "tools",
               ".github/scripts/check-ribbon-resources.py")
RIBBON_SOURCE = "src/ribbon/"     # mirrors customUI/ in both packages (tools/build_ribbon_package.py)
RIBBON_PART = "customUI/"


def require(condition: object, message: str) -> None:
    if not condition:
        raise ValueError(message)


def read_object(path: Path) -> dict[str, Any]:
    value: object = json.loads(path.read_text(encoding="utf-8"))
    require(isinstance(value, dict), f"{path}: expected an object")
    return cast(dict[str, Any], value)


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def version_tuple(version: str) -> tuple[int, ...]:
    return tuple(int(part) for part in version.split("."))


def package_names(version: str) -> dict[str, str]:
    """The packages a release of this version publishes: record host -> file name."""
    names = {"xlam": f"DATETIMEPICKER.v{version}.xlam", "xlsm": f"DATETIMEPICKER-demo-v{version}.xlsm"}
    if version_tuple(version) >= STARTER_SINCE:
        names[STARTER] = f"DATETIMEPICKER-starter-v{version}.xlsm"
    return names


def checkout_options(root: Path, sha: str) -> list[str]:
    """Read attributes from the candidate when the working tree has others."""
    wanted = git_text(root, "rev-parse", "--verify", "--quiet", f"{sha}:.gitattributes").stdout.strip()
    present = (git_text(root, "hash-object", "--", ".gitattributes", check=True).stdout.strip()
               if (root / ".gitattributes").is_file() else "")
    return [] if wanted == present else [f"--attr-source={sha}"]


def project_configuration(projects: dict[str, Any], name: str) -> dict[str, Any]:
    configurations = as_dict(projects.get("configurations"), PROJECTS)
    return as_dict(configurations.get(name), f"{PROJECTS} {name}")


def candidate_inputs(root: Path, sha: str, starter: bool = False) -> list[dict[str, Any]]:
    """Every build and test input at the candidate, hashed as a checkout writes it.

    The bytes are those of a fresh checkout of the candidate (line endings as
    its .gitattributes say), which is what the builds and the source runs read.
    With starter, the candidate's starter configuration counts as well.
    """
    listed = git_bytes(root, "ls-tree", "-r", "-z", "--name-only", sha, "--", *INPUT_PATHS, check=True).stdout
    paths = sorted(item.decode("utf-8") for item in listed.split(b"\0") if item)
    require(paths, f"No build inputs at {sha[:12]}")
    projects = as_dict(json.loads(git_text(root, "show", f"{sha}:{PROJECTS}", check=True).stdout), PROJECTS)
    configuration = project_configuration(projects, RELEASE_CONFIGURATION)
    modules = set(configuration.get("modules") or [])
    documents = set(configuration.get("document_modules") or [])
    companions = {name[:-4] + ".frx" for name in modules if name.endswith(".frm")}
    ribbon = configuration.get("ribbon")
    missing = sorted((modules | documents | companions | {ribbon}) - set(paths), key=str)
    require(modules and isinstance(ribbon, str) and not missing,
            f"{PROJECTS} {RELEASE_CONFIGURATION} names files that are not build inputs: {missing}")
    if starter:
        embedded = project_configuration(projects, STARTER_CONFIGURATION)
        own = set(embedded.get("modules") or [])
        own_documents = set(embedded.get("document_modules") or [])
        production = {name for name in modules if name.startswith("src/")}
        require(own == production and "ribbon" not in embedded,
                f"{PROJECTS} {STARTER_CONFIGURATION} must list exactly the src/ modules of "
                f"{RELEASE_CONFIGURATION} and no Ribbon; different: {sorted(own ^ production)}")
        require(own_documents and own_documents <= set(paths),
                f"{PROJECTS} {STARTER_CONFIGURATION} needs a tracked document module")
        documents |= own_documents
    options = checkout_options(root, sha)
    inputs = []
    for path in paths:
        data = git_bytes(root, *options, "cat-file", "--filters", f"{sha}:{path}", check=True).stdout
        entry: dict[str, Any] = {"path": path, "size": len(data), "sha256": sha256_bytes(data)}
        if path in documents:
            entry["role"] = "document-module"
        elif path in modules or path in companions:
            entry["role"] = "vbe-import"
        elif path.startswith(RIBBON_SOURCE):
            entry["role"] = "package-part"
            entry["part"] = RIBBON_PART + path[len(RIBBON_SOURCE):]
        elif path.startswith(("tools/", ".github/")):
            entry["role"] = "tooling"
        else:
            entry["role"] = "other"
        inputs.append(entry)
    return inputs


def as_dict(value: object, where: str) -> dict[str, Any]:
    require(isinstance(value, dict), f"{where}: expected an object")
    return cast(dict[str, Any], value)


def release_manifest(root: Path, record: dict[str, Any], assets_dir: Path, evidence: bytes) -> dict[str, Any]:
    """The manifest of a release record, every value recomputed from Git and the files."""
    sha = record["candidate_sha"]
    documents = record.get("documents")
    require(isinstance(documents, list) and len(documents) == 1 and isinstance(documents[0], dict),
            "The record needs exactly one document, the user manual PDF")
    pdf = cast(dict[str, Any], cast(list[object], documents)[0])
    pdf_path = assets_dir / str(pdf.get("filename"))
    require(pdf.get("filename") == f"DATETIMEPICKER-user-manual-{record['tag']}.pdf"
            and pdf_path.is_file() and not pdf_path.is_symlink(),
            f"{pdf_path.name}: the user manual PDF is missing or a symlink")
    require(pdf.get("size") == pdf_path.stat().st_size and pdf.get("sha256") == sha256_file(pdf_path),
            f"{pdf_path.name}: differs from the PDF in the record")
    assets = [{"role": ROLES[asset["host"]], "filename": asset["filename"], "size": asset["size"],
               "sha256": asset["sha256"]} for asset in record["assets"]]
    assets.append({"role": "user-manual", "filename": pdf["filename"], "size": pdf["size"],
                   "sha256": pdf["sha256"]})
    assets.append({"role": "evidence", "filename": EVIDENCE, "size": len(evidence),
                   "sha256": sha256_bytes(evidence)})
    return {"schema_version": MANIFEST_SCHEMA, "hash_algorithm": HASH_ALGORITHM, "candidate_sha": sha,
            "version": record["version"], "tag": record["tag"], "configuration": RELEASE_CONFIGURATION,
            "inputs": candidate_inputs(root, sha, version_tuple(record["version"]) >= STARTER_SINCE),
            "assets": sorted(assets, key=lambda item: item["filename"])}


def check_ribbon_parts(inputs: list[dict[str, Any]], assets_dir: Path, filenames: list[str]) -> None:
    """Each of these packages carries exactly the Ribbon source parts, byte for byte."""
    wanted = {item["part"]: item["sha256"] for item in inputs if item["role"] == "package-part"}
    require(wanted, "The manifest has no Ribbon parts")
    for filename in filenames:
        try:
            with zipfile.ZipFile(assets_dir / filename) as archive:
                found = {name: sha256_bytes(archive.read(name)) for name in archive.namelist()
                         if name.startswith(RIBBON_PART) and not name.endswith("/")}
        except (OSError, zipfile.BadZipFile) as error:
            raise ValueError(f"{filename}: cannot be read as a package ({error})") from error
        require(set(found) == set(wanted),
                f"{filename}: Ribbon parts {sorted(set(found) ^ set(wanted))} differ from {RIBBON_SOURCE}")
        changed = sorted(part for part, digest in found.items() if wanted[part] != digest)
        require(not changed, f"{filename}: Ribbon parts {changed} differ from {RIBBON_SOURCE}")


def check_no_ribbon(assets_dir: Path, filename: str) -> None:
    """The starter workbook has no Ribbon part, so its project needs no Ribbon callback."""
    try:
        with zipfile.ZipFile(assets_dir / filename) as archive:
            found = sorted(name for name in archive.namelist() if name.lower().startswith(RIBBON_PART.lower()))
    except (OSError, zipfile.BadZipFile) as error:
        raise ValueError(f"{filename}: cannot be read as a package ({error})") from error
    require(not found, f"{filename}: the starter workbook must have no Ribbon part: {found}")


def validate_manifest(root: Path, record: dict[str, Any], assets_dir: Path, manifest: dict[str, Any],
                      evidence: bytes) -> None:
    """Fail closed unless the manifest is exactly the one recomputed for this record."""
    require(manifest.get("schema_version") == MANIFEST_SCHEMA, "Unsupported manifest schema")
    require(manifest.get("hash_algorithm") == HASH_ALGORITHM, f"The manifest must use {HASH_ALGORITHM}")
    for field in ("candidate_sha", "version", "tag"):
        require(manifest.get(field) == record.get(field), f"Manifest {field} differs from the evidence")
    require(json.loads(evidence) == record, f"The {EVIDENCE} bytes are not this record")
    expected = release_manifest(root, record, assets_dir, evidence)
    inputs = manifest.get("inputs")
    if inputs != expected["inputs"]:
        found = {item.get("path"): item for item in inputs} if isinstance(inputs, list) and all(
            isinstance(item, dict) for item in inputs) else {}
        wanted = {item["path"]: item for item in expected["inputs"]}
        differ = sorted(path for path in set(found) | set(wanted) if found.get(path) != wanted.get(path))
        raise ValueError(f"Manifest inputs differ from {record['candidate_sha'][:12]}: "
                         f"{', '.join(map(str, differ[:5])) or 'invalid list'}")
    require(manifest.get("assets") == expected["assets"],
            f"Manifest assets differ from the evidence, the PDF or the {EVIDENCE} bytes")
    require(manifest == expected, "The manifest has fields that differ from the recomputed manifest")
    filenames = [asset["filename"] for asset in record["assets"]]
    check_ribbon_parts(expected["inputs"], assets_dir,
                       [asset["filename"] for asset in record["assets"] if asset["host"] != STARTER])
    for asset in record["assets"]:
        if asset["host"] == STARTER:
            check_no_ribbon(assets_dir, asset["filename"])
    check_stamps(assets_dir, filenames, record["candidate_sha"], record["version"])


def check_stamps(assets_dir: Path, filenames: list[str], sha: str, version: str) -> None:
    """Each package's build stamp names the release commit and version (#16)."""
    for filename in filenames:
        try:
            found = read_stamp(assets_dir / filename)
        except PackageError as error:
            raise ValueError(f"{filename}: build stamp: {error}") from error
        require(found[COMMIT] == sha and found[VERSION] == version,
                f"{filename}: stamped {found[COMMIT][:12]} {found[VERSION]}, not {sha[:12]} {version}")


def check_packs(asset: dict[str, Any], host: str) -> None:
    """Both regression packs ran completely inside the package."""
    for pack in ("standard", "ui_smoke"):
        result = asset.get(pack)
        require(isinstance(result, dict), f"{host}: {pack} result required")
        result = cast(dict[str, Any], result)
        require(result.get("state") == "PASS", f"{host}: {pack} did not PASS")
        for count in ("run", "passed", "failed", "cleanup_failures", "expected_run", "suites", "expected_suites"):
            require(type(result.get(count)) is int, f"{host}: {pack}.{count} must be an integer")
        require(result["run"] == result["passed"] == result["expected_run"] > 0
                and result["failed"] == result["cleanup_failures"] == 0
                and result["suites"] == result["expected_suites"] > 0,
                f"{host}: {pack} is failed, incomplete or has cleanup failures")


def check_starter(asset: dict[str, Any], host: str) -> None:
    """Every automated package check of the starter build passed, and the record claims no regression pack."""
    require("standard" not in asset and "ui_smoke" not in asset,
            f"{host}: the starter workbook has no regression harness, so it cannot record a pack")
    checks = asset.get("package_checks")
    require(isinstance(checks, dict) and set(checks) == set(STARTER_CHECKS),
            f"{host}: package_checks must record exactly {', '.join(STARTER_CHECKS)}")
    failed = [name for name in STARTER_CHECKS if cast(dict[str, Any], checks)[name] != "PASS"]
    require(not failed, f"{host}: package checks did not PASS: {', '.join(failed)}")


def validate(root: Path, record: dict[str, Any], assets_dir: Path, static: dict[str, Any],
             require_tag: bool = False, manifest: dict[str, Any] | None = None,
             evidence: bytes | None = None) -> dict[str, Any]:
    """Fail closed on missing evidence, stale identity, failures or changed bytes."""
    require(record.get("schema_version") == 1, "Unsupported evidence schema")
    sha = record.get("candidate_sha")
    require(isinstance(sha, str) and re.fullmatch(r"[0-9a-f]{40}", sha), "Full candidate SHA required")
    sha = cast(str, sha)
    resolved = git_text(root, "rev-parse", "--verify", f"{sha}^{{commit}}", check=True).stdout.strip()
    require(resolved == sha, "Candidate must identify a commit")
    main = git_text(root, "rev-parse", "--verify", "refs/remotes/origin/main^{commit}", check=True).stdout.strip()
    ancestry = git_text(root, "merge-base", "--is-ancestor", sha, main)
    require(ancestry.returncode == 0,
            "Candidate must be reachable from fetched origin/main; run git fetch origin main")
    version = git_text(root, "show", f"{sha}:VERSION", check=True).stdout.strip()
    require(re.fullmatch(r"(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)", version), "Invalid candidate VERSION")
    require(record.get("version") == version and record.get("tag") == f"v{version}", "Version/tag mismatch")
    changelog = git_text(root, "show", f"{sha}:CHANGELOG.md", check=True).stdout
    require(re.search(rf"^## \[{re.escape(version)}\] - \d{{4}}-\d{{2}}-\d{{2}}$", changelog, re.M),
            "Candidate needs a dated changelog section")
    if require_tag:
        ref = "refs/tags/" + record["tag"]
        require(git_text(root, "cat-file", "-t", ref, check=True).stdout.strip() == "tag", "Annotated tag required")
        require(git_text(root, "rev-parse", ref + "^{commit}", check=True).stdout.strip() == sha,
                "Tag targets another commit")
    require(static.get("status") == "pass" and static.get("candidate_sha") == sha
            and static.get("dirty") is False and static.get("mode") == "committed",
            "Static report must PASS on the clean exact committed candidate")
    checks = static.get("checks")
    require(isinstance(checks, list) and bool(checks)
            and all(isinstance(c, dict) and c.get("exit_code") == 0 for c in checks),
            "Static report has no successful checks")
    checks = cast(list[dict[str, Any]], checks)
    require(len(checks) == len(STATIC_CHECKS) and {c.get("name") for c in checks} == STATIC_CHECKS,
            "Static report is incomplete or contains duplicate checks")
    assets = record.get("assets")
    expected = package_names(version)
    require(isinstance(assets, list) and len(assets) == len(expected),
            f"Exactly {len(expected)} package records required")
    assets = cast(list[object], assets)
    require(all(isinstance(a, dict) for a in assets), "Invalid package records")
    assets = cast(list[dict[str, Any]], assets)
    require({a.get("host") for a in assets} == set(expected), f"Package hosts required: {', '.join(expected)}")
    for asset in assets:
        host = asset["host"]
        require(asset.get("filename") == expected[host], f"Unexpected {host} package name")
        require(asset.get("candidate_sha") == sha, f"{host}: stale package source identity")
        path = assets_dir / expected[host]
        require(path.is_file() and not path.is_symlink(), f"{host}: package is missing or a symlink")
        require(type(asset.get("size")) is int and asset["size"] > 0
                and path.stat().st_size == asset["size"], f"{host}: size mismatch")
        with path.open("rb") as handle:
            digest = hashlib.sha256()
            for block in iter(lambda: handle.read(1024 * 1024), b""):
                digest.update(block)
        require(asset.get("sha256") == digest.hexdigest(), f"{host}: SHA-256 mismatch")
        try:
            metadata = check_package(path)
        except SanitizeError as error:
            raise ValueError(f"{host}: {error}") from error
        require(not metadata, f"{host}: package carries build-machine metadata ({'; '.join(metadata)}); "
                "run tools/sanitize_package.py before testing and hashing")
        require(asset.get("compile") == "PASS", f"{host}: compile has not passed")
        environment = asset.get("environment")
        require(isinstance(environment, dict), f"{host}: environment required")
        environment = cast(dict[str, Any], environment)
        for field in STARTER_ENVIRONMENT if host == STARTER else PACK_ENVIRONMENT:
            require(isinstance(environment.get(field), str) and environment[field].strip(),
                    f"{host}: environment.{field} required")
        (check_starter if host == STARTER else check_packs)(asset, host)
    manual = record.get("manual")
    require(isinstance(manual, dict) and set(manual) == set(MANUAL), "All manual matrix records required")
    manual = cast(dict[str, Any], manual)
    limitations = []
    for name in MANUAL:
        item = manual[name]
        require(isinstance(item, dict), f"{name}: invalid manual record")
        require(item.get("status") in {"PASS", "NOT RUN"}, f"{name}: unresolved failure or unknown status")
        require(isinstance(item.get("detail"), str) and item["detail"].strip(), f"{name}: describe evidence or gap")
        if item["status"] == "NOT RUN":
            require(isinstance(item.get("accepted_by"), str) and item["accepted_by"].strip(),
                    f"{name}: gap has not been explicitly accepted")
            limitations.append({"check": name, "detail": item["detail"], "accepted_by": item["accepted_by"]})
    if manifest is not None:
        require(evidence is not None, f"Checking {MANIFEST} needs the {EVIDENCE} bytes")
        validate_manifest(root, record, assets_dir, manifest, cast(bytes, evidence))
    else:
        require(version_tuple(version) < MANIFEST_SINCE,
                f"{MANIFEST} is required from v{'.'.join(map(str, MANIFEST_SINCE))}")
    return {"schema_version": 1, "candidate_sha": sha, "tag": record["tag"],
            "verified_main_sha": main,
            "status": "pass_with_limitations" if limitations else "pass",
            "accepted_limitations": limitations, "tag_verified": require_tag,
            "manifest_verified": manifest is not None,
            "scope": "Record consistency and local hashes; Excel assertions are maintainer-supplied."}


def prepare(root: Path, candidate: str, assets_dir: Path) -> dict[str, Any]:
    """Prepare an explicitly untested record; fill results after testing these bytes."""
    require(re.fullmatch(r"[0-9a-f]{40}", candidate), "Full candidate SHA required")
    version = git_text(root, "show", f"{candidate}:VERSION", check=True).stdout.strip()
    require(re.fullmatch(r"\d+\.\d+\.\d+", version), "Invalid candidate VERSION")
    assets = []
    for host, filename in package_names(version).items():
        path = assets_dir / filename
        digest = hashlib.sha256()
        with path.open("rb") as handle:
            for block in iter(lambda: handle.read(1024 * 1024), b""):
                digest.update(block)
        fields = STARTER_ENVIRONMENT if host == STARTER else PACK_ENVIRONMENT
        results: dict[str, Any] = (
            {"package_checks": {name: "NOT RUN" for name in STARTER_CHECKS}} if host == STARTER else
            {pack: {"state": "NOT RUN", "run": 0, "passed": 0, "failed": 0, "cleanup_failures": 0,
                    "expected_run": 0, "suites": 0, "expected_suites": 0} for pack in ("standard", "ui_smoke")})
        assets.append({"host": host, "filename": filename, "size": path.stat().st_size,
                       "sha256": digest.hexdigest(), "candidate_sha": candidate,
                       "compile": "NOT RUN", "environment": {field: "" for field in fields}, **results})
    return {"schema_version": 1, "candidate_sha": candidate, "version": version,
            "tag": f"v{version}", "assets": assets,
            "manual": {name: {"status": "NOT RUN", "detail": "", "accepted_by": ""} for name in MANUAL}}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--evidence", type=Path)
    parser.add_argument("--assets-dir", type=Path, required=True)
    parser.add_argument("--static-report", type=Path)
    parser.add_argument("--manifest", type=Path, help=f"{MANIFEST}; required from v1.3.0")
    parser.add_argument("--write-manifest", type=Path,
                        help=f"Write the {MANIFEST} of --evidence and --assets-dir to this new file")
    parser.add_argument("--prepare", action="store_true")
    parser.add_argument("--candidate-sha")
    parser.add_argument("--require-tag", action="store_true")
    parser.add_argument("--output", type=Path, default=Path("test-results/release-check.json"))
    args = parser.parse_args()
    if args.prepare and not args.candidate_sha:
        parser.error("--prepare requires --candidate-sha")
    if args.write_manifest and (args.prepare or not args.evidence):
        parser.error("--write-manifest requires --evidence and cannot be combined with --prepare")
    if not args.prepare and not args.write_manifest and (not args.evidence or not args.static_report):
        parser.error("validation requires --evidence and --static-report")
    if args.write_manifest:
        try:
            require(not args.write_manifest.exists(), f"Refusing to overwrite {args.write_manifest}")
            evidence = args.evidence.read_bytes()
            record = read_object(args.evidence)
            require(isinstance(record.get("assets"), list) and isinstance(record.get("candidate_sha"), str),
                    f"{args.evidence}: not a release record")
            write_json(args.write_manifest, release_manifest(args.root, record, args.assets_dir, evidence))
        except (ValueError, OSError, KeyError) as error:
            print(f"FAIL: {error}")
            return 1
        except subprocess.CalledProcessError as error:
            stderr = error.stderr.decode("utf-8", "replace") if isinstance(error.stderr, bytes) else error.stderr
            print(f"FAIL: Git could not read the candidate: {(stderr or '').strip()}")
            return 1
        print(f"Wrote {args.write_manifest}; validate it with --manifest")
        return 0
    try:
        if args.prepare:
            require(not args.output.exists(), "Refusing to overwrite an existing evidence record")
            write_json(args.output, prepare(args.root, args.candidate_sha, args.assets_dir))
            print(f"Prepared {args.output}; Excel results are NOT RUN")
            return 0
        report = validate(args.root, read_object(args.evidence), args.assets_dir,
                          read_object(args.static_report), args.require_tag,
                          read_object(args.manifest) if args.manifest else None,
                          args.evidence.read_bytes())
    except (ValueError, OSError) as error:
        report = {"status": "fail", "error": str(error)}
    except subprocess.CalledProcessError as error:
        stderr = error.stderr.decode("utf-8", "replace") if isinstance(error.stderr, bytes) else error.stderr
        report = {"status": "fail", "error": f"Git identity lookup failed: {(stderr or '').strip()}"}
    # A failed preparation must not overwrite an existing certification record.
    if not args.prepare:
        require(args.output.resolve() != args.evidence.resolve(), "Output must not overwrite evidence")
        require(args.output.resolve() != args.static_report.resolve(), "Output must not overwrite static report")
        require(not args.manifest or args.output.resolve() != args.manifest.resolve(),
                "Output must not overwrite the manifest")
        write_json(args.output, report)
    print(json.dumps(report, indent=2))
    return 1 if report["status"] == "fail" else 0


if __name__ == "__main__":
    raise SystemExit(main())
