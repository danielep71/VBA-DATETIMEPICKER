# 🚀 VBA DateTimePicker Release Guide

[![Release model: exact source](https://img.shields.io/badge/release-exact%20source-0969da)](#release-invariants)
[![Versioning: SemVer](https://img.shields.io/badge/versioning-SemVer-3f4551)](#versioning)
[![Evidence: required](https://img.shields.io/badge/evidence-required-success)](#evidence-record)
[![Security policy](https://img.shields.io/badge/security-policy-success)](SECURITY.md)
[![License: Apache 2.0](https://img.shields.io/badge/license-Apache_2.0-yellow.svg)](LICENSE)

This maintainer guide turns a reviewed commit into a traceable VBA DateTimePicker release. Source identity, validation, packaging, provenance, and publication must describe the same candidate.

> [!IMPORTANT]
> The release candidate must preserve **both** classes of package source:
> VBE/VBA inputs (including `UF_DatePicker.frm` with its adjacent
> `UF_DatePicker.frx` companion) and Open XML package inputs. The Ribbon is not
> created by VBE import or VBA compilation: `src/ribbon/customUI.xml`, its
> relationship part and every custom image it references must be injected into
> the Office package separately.

## 🧭 Release profile

| Property | Requirement |
| --- | --- |
| Project maturity | Versioned library with source and add-in deployment routes |
| Version source | [VERSION](VERSION) |
| Version scheme | Semantic Versioning |
| Tag format | Lower-case `vX.Y.Z` matching `VERSION` |
| Changelog | [CHANGELOG.md](CHANGELOG.md) |
| Installation contract | [INSTALLATION.md](INSTALLATION.md) |
| Vulnerability handling | [SECURITY.md](SECURITY.md) |
| License | [Apache 2.0](LICENSE) |

<a id="release-invariants"></a>
## 🔒 Release invariants

A release is valid only when all of these statements are true:

1. The candidate is identified by its full SHA and is reachable from protected `main`.
2. Release scope is frozen; unrelated work is deferred.
3. `VERSION`, changelog, package metadata, and current-version documentation agree.
   Module implementation-history headers are not release-version fields.
4. Static checks pass on the exact candidate.
5. VBA compiles and project-specific certification passes on that candidate.
6. Every binary artifact is built from that candidate, then tested as packaged.
7. Hashes and evidence bind artifacts to the candidate and tool environment.
8. The annotated lower-case tag points to the certified commit.
9. The GitHub Release uses that tag and the reviewed notes and assets.
10. Post-publication checks confirm that a new user can retrieve and validate it.

If an invariant is false, stop and repair the candidate. Never compensate by editing an already-tested artifact manually.

## 🗂️ Authority map

| Concern | Authoritative record |
| --- | --- |
| Current project version | `VERSION` |
| User-visible changes | `CHANGELOG.md` |
| Released source identity | Annotated Git tag and full commit SHA |
| Supported installation | `INSTALLATION.md` |
| Published binaries | GitHub Release assets |
| Integrity | SHA-256 hashes recorded with the release |
| Validation | Evidence record retained for the candidate |
| Vulnerability disclosure | `SECURITY.md` |
| Wiki guides | Wiki pages, each stamped with the release and commit it applies to; never authoritative over this repository |

<a id="versioning"></a>
## 🧮 Versioning

Use `MAJOR.MINOR.PATCH` without a leading `v` inside `VERSION`.

- **MAJOR**: incompatible public API, behavior, file-format, or migration change.
- **MINOR**: backward-compatible capability.
- **PATCH**: backward-compatible correction or package/documentation fix included in the release.
- Use pre-release identifiers only when their support meaning is documented.

The Git tag adds the lower-case prefix: version `1.2.3` becomes annotated tag `v1.2.3`. Do not use upper-case `V`, moving tags, or a tag that differs from `VERSION`.

## ✅ Readiness review

- `M_DatePicker`, the `M_DP_*` modules, the three classes and the UserForm pair match `INSTALLATION.md`; they compile without the `demo/` modules ([#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86)).
- In the session used for certification only the copy under test is active, except in the checks that need a second copy.
- Every planned item is merged or explicitly deferred.
- Compatibility and migration consequences are understood.
- Security-sensitive work has completed private handling where necessary.
- The working tree, exported VBA sources, and non-VBE package inputs are reproducible.
- When the Ribbon is shipped, a clean checkout contains `src/ribbon/customUI.xml`
  plus every relationship part and custom image required to package it, and
  `.github/scripts/check-ribbon-resources.py` passes ([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90)).
- Maintainers and required reviewers are available.

Test both embedded-source and add-in consumption if both are advertised for the release.

<a id="one-command"></a>

## ⚡ One command: `tools/Release.cmd`

Sections 5 to 11 are run by one command on the Windows host
([#222](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/222)). Prepare
sections 1 to 4 as before: integrate into `main`, then check out the exact
integration commit with a clean tree. Run a dry run first:

```powershell
git fetch origin main --tags
git switch --detach origin/main
.\tools\Release.cmd -DryRun -Title "<short title>" -Refs 88,89 -EvidenceIssue <n>
.\tools\Release.cmd -Title "<short title>" -Refs 88,89 -EvidenceIssue <n>
```

It stops at the first failure and runs, in order:

1. **preflight**. The checkout must be exactly `origin/main` with a clean tree,
   and `VERSION` must have a dated CHANGELOG section. The tag and the GitHub
   Release must not exist yet, and the static-checks workflow must have a
   successful push run on `main` for this commit. GitHub CLI must be signed in,
   and Python with the documentation packages must be available;
2. the static gates: the `static-checks.json` that CI wrote on that push run is
   downloaded and must be a clean committed PASS of all thirteen gates for this
   commit (the same report `release-check.yml` reads); the Ribbon check runs
   locally, with its output kept (section 5);
3. both source runs, `tools/Certify-Excel.ps1` standard and `-WithUISmoke`
   (section 6);
4. the add-in, demo and starter builds with the release file names; they ask
   nothing and check each reopened package by automation (section 7, step 9).
   A version before 1.4.0 publishes no starter workbook;
5. both packs inside the add-in and the demo workbook, `Certify-Excel.ps1
   -Package` (section 7, step 10). The starter workbook carries no regression
   harness;
6. the user manual PDF that the **User manual PDF** workflow rendered for this
   commit on its push run on `main`, downloaded from CI and checked against the
   commit;
7. the six manual checks, recorded as NOT RUN and accepted by the Git
   `user.name` of the checkout; the release notes list them as accepted gaps;
8. the evidence, with `tools/assemble_release.py`: `release-evidence.json`
   and its [release manifest](#release-manifest), validated by
   `check_release.py`, the tag message and the release notes (sections 8 and
   9);
9. a final confirmation: you type the tag;
10. the annotated tag, pushed, and the GitHub Release with the packages, the
    PDF, `release-evidence.json` and `release-manifest.json` (sections 9 and
    10). The published files
    are downloaded again and validated with `--require-tag`, and the
    **Verify published release evidence** workflow runs on its own (section 11).

`-DryRun` does steps 1 to 9 and stops before the tag; `-Rehearse` tries steps
2 to 7 on a checkout that is not a release candidate yet. `-Resume <folder>`
continues a run that stopped: the preflight runs again, the steps that passed
are kept, and the run continues from the first one that did not; the files to
publish are always checked against the evidence again before the confirmation. Everything goes into one
folder next to the checkout, `DATETIMEPICKER-release-vX.Y.Z-<sha12>-<stamp>`,
ending with `release.txt` and `release.json`
([tools/README.md](tools/README.md#run-the-whole-release-windows)). The sections
below remain the reference for what each step checks and for doing a step by
hand.

## 1. Open the release branch, then freeze the candidate

### Start of the release cycle

Create `release/vX.Y.Z` from current protected `main` at the start of the cycle.
Collect reviewed task PRs there, following
[CONTRIBUTING.md](CONTRIBUTING.md#release-branches). Update every Dependabot
`target-branch` for the new cycle; it takes effect when integrated into `main`.

### Freeze and integrate

1. Stop feature work and review the complete delta from the previous release tag
   (optionally with the VBA style and performance review below).
2. Complete version, changelog and documentation preparation (sections 2–4).
3. Pass PR checks, audit the release tracker (below) and record final-head
   review, then integrate into `main` with a merge commit. Recreate the release branch at `main` if it was deleted;
   restore open task PR bases. No sync PR is needed after recreation at that SHA.
4. Fetch `origin/main`, check out the exact integration commit and record its
   full SHA as `candidate_sha`. This **main commit after integration** is the
   candidate to certify, build, test and tag; the pre-merge SHA is not interchangeable.
5. Run sections 5–7 on that clean candidate. Require a successful static-checks
   **push run on main** for this exact SHA, as `release-check.yml` requires.

```bash
git fetch --tags --prune
git rev-parse HEAD
git status --short
git diff --stat <previous-tag>..HEAD
git diff --name-status <previous-tag>..HEAD
```

Use **direct previous-tag → candidate endpoint semantics** for the release delta.
Do not use three-dot merge-base semantics here: release review asks what changed
between the source actually released last time and the source being proposed
now. Review the full diff as needed after the stat/name-status pass.

A dirty tree, unknown generated file, or unreviewed binary delta is blocking.

### Optional: review style and performance of the VBA delta

Not required for certification. It is worth running when the release changes a
lot of VBA, during step 1, while fixes can still land through task pull
requests. List the changed components with:

```bash
git diff --stat <previous-tag>..HEAD -- '*.bas' '*.cls' '*.frm'
```

- **Style.** Read the changed procedures against the house style.
  `check_vba_jumps` already enforces banners, header fields and the Author and
  Updated lines; look for what it does not check: intent comments and
  indentation, aligned declarations, naming, `Next` with its counter, explicit
  compare modes, `Select Case` with `Case Else`, and error handlers that read
  `Err` before any cleanup.
- **Performance.** On the paths users run often (showing the picker,
  write-back, table fill), look for sheet access inside a loop where one array
  read or write would do, `Select` or `Activate`, a string or array grown inside
  a loop, a lookup per row, and `ScreenUpdating`, `Calculation` or
  `EnableEvents` left off on an error path. Claim a speed-up only from a
  before-and-after timing on the same data.
- **Outcome.** Fix findings through ordinary task pull requests, with behavior
  unchanged and Updated moved where code changes. Open an issue in the next
  milestone for anything deferred. A finding whose fix changes behavior is a
  release decision, not a cleanup.

### Audit the release tracker

Run this once the scope is frozen and before the integration PR is merged. It
checks the issues and pull requests of the release, not the source. Page through
every list to the end and name anything you did not examine.

1. **Closed issues of the milestone.** Reopen or correct an issue that is closed
   without evidence. Each ticked criterion must hold against the merge commit,
   the CI result and the review of the final head, and the resolution line must
   name the pull request, the squash commit, the CI and that review.
2. **Open issues.** Check that the text matches the current state, that links
   still resolve, that the `blocked` label has a real open dependency and the
   dependency still exists, and that the Schedule section is aligned (Start,
   Target, milestone due date). Close an issue only with evidence; defer one
   explicitly, with the reason, if it will not ship.
3. **Release pull requests.** Resolve a review thread only when it is addressed.
   The Final-head record names the head that is merged, and keeps self-review,
   automated review, CI and manual testing apart. Look also for review threads
   posted on a merged head after its merge, which nobody has answered (see
   CONTRIBUTING, Final-head review).
4. **Repository text.** Look for references copied from another repository,
   and for third-person wording about the maintainer in text written on their
   behalf. Keep employer, client and personal data out of everything public.
5. **Record.** Note the date, what was covered, what was fixed and what was not
   examined, in the certification record (section 6, release tracker audit).

The maintainer may also clear personal GitHub notifications for the repository.
That is not part of the audit: the repository cannot show it.

## 2. Synchronize version surfaces

Update every applicable surface in one reviewable change:

- `VERSION`
- `CHANGELOG.md`
- current-version package metadata (module headers carry no version; the demo
  builder header points to `VERSION`)
- README compatibility and installation examples
- Ribbon XML or package metadata when changed

Search for the prior version and retain only intentional historical references. Never rewrite historical changelog sections or immutable evidence.

## 3. Finalize the changelog

Move relevant entries from **Unreleased** into a dated `[MAJOR.MINOR.PATCH] - YYYY-MM-DD` section.

- Describe user-visible behavior, not commit mechanics.
- Use Added, Changed, Deprecated, Removed, Fixed, and Security where applicable.
- Link issues or pull requests when they improve traceability.
- Do not claim an artifact, platform, or guarantee that was not certified.
- Keep an empty Unreleased section for future work.
- Add or verify the comparison link for the new version.

## 4. Verify documentation and installation

- Follow [INSTALLATION.md](INSTALLATION.md) from a clean environment.
- Verify source paths, import order, module names, prerequisites, and upgrades.
- Confirm README examples use the supported API and current version.
- Check [CONTRIBUTING.md](CONTRIBUTING.md), [SECURITY.md](SECURITY.md), and license links.
- Remove stale commands and promises beyond the tested support matrix.

### Prepare the wiki

The [wiki](https://github.com/danielep71/VBA-DATETIMEPICKER/wiki) is a separate
repository, `VBA-DATETIMEPICKER.wiki.git`; pull requests do not change it.
Prepare its update here, against the frozen release branch, and publish it in
section 11:

- List the pages to review: the wiki pages named in the release's pull
  requests, and every page whose subject has an entry in the dated CHANGELOG
  section.
- In a local clone of the wiki, correct each listed page against the frozen
  release branch.
- Set each changed page's `Applies to` stamp to the new version, and note
  whether the page had a full or a targeted review. A page checked only in part
  keeps the commit of its last full review (section 11 shows the stamp).
- Add the release section to `UPDATE_NOTES`: the pages changed, why, and
  whether each review was full or targeted.
- Do not push yet. Until the GitHub Release exists, wiki readers still use the
  previous version.

If the release branch changes after this review, check the affected pages
again.

## 5. Run static gates

Run the local/CI tooling described in [tools/README.md](tools/README.md):

```sh
python tools/check.py --ci
```

Use one `release-evidence.json` for the candidate's package hashes, both-host
Excel results and disclosed manual gaps. `tools/check_release.py --prepare`
creates an untested record; validation never substitutes for Excel testing.
See the tooling guide for the preparation, validation and published-package
verification commands. This applies to future candidates containing the tools;
closed v1.2.2 evidence is not reopened.


- Validate exported VBA headers and file pairs.
- Treat VBE/VBA source and Open XML package source as separate completeness gates:

  ```text
  VBE/VBA source
    .bas / .cls / .frm + required .frx companions

  Open XML package source (src/ribbon/ mirrors the package's customUI/ folder)
    src/ribbon/customUI.xml               Office 2007 Ribbon format (2006/01)
    src/ribbon/_rels/customUI.xml.rels    image id -> package file mapping
    src/ribbon/images/*.png               every custom image the XML references
  ```

- When the Ribbon is shipped, run
  `python .github/scripts/check-ribbon-resources.py --root src/ribbon`. It proves that every
  custom `image` dependency has a tracked file and an explicit package mapping,
  and that the part's namespace matches its file name. The **Check Ribbon
  resources** workflow runs it on pull requests into `main` or `release/**` and
  on pushes to those branches when `src/ribbon/`, the script or the workflow
  changes. Missing Ribbon XML, relationships, or referenced
  custom resources are a **blocking package-source failure**.
  This is a required separate release record, not one of the thirteen
  `static-checks.json` gates. Run it locally on the exact clean candidate and
  retain the command, SHA and successful output even when the path-filtered
  workflow has no run. Do not infer success from a skipped workflow.
- Do not treat **Debug → Compile VBAProject** as proof of Ribbon/package
  completeness. VBE compilation cannot see Open XML Ribbon parts.
- Check 32-bit and 64-bit declarations and scan for credentials or generated noise.

Capture commands, tool versions, timestamps, and complete results. Rerun affected gates after any change.

## 6. Certify in Excel

- Run **Debug → Compile VBAProject** on the exact candidate.
- Run `TST_DP_RunAll`.
  `tools/Certify-Excel.cmd` does both from a clean checkout in one step and
  writes an evidence folder naming the commit and host
  ([tools/README.md](tools/README.md#run-the-regression-pack-in-excel-windows)).
- Run `TST_DP_RunAll_WithUISmoke` in an interactive desktop session.
- Exercise `DP_Show` and `DP_Close`, including provider, write-back, and formula scenarios.

Certification rules:

- Use a clean workbook or documented clean fixture.
- Import only candidate files.
- Record Excel version, Windows version, and Office bitness.
- Test the advertised environment matrix.
- Treat warnings, repairs, or unexplained numerical deltas as failures.
- If the candidate SHA changes after certification, the prior exact-source
  evidence no longer certifies the new candidate; rerun the affected static and
  Excel gates.
- If the candidate SHA changes after release artifacts have been built, **discard
  the prior package-test and hash evidence**. Rebuild the artifacts from the new
  exact candidate, reopen and package-test them again, and compute new hashes
  only after those exact rebuilt files pass.

## 7. Build release artifacts

Planned outputs:

- `release-assets/DATETIMEPICKER.vX.Y.Z.xlam` add-in (required)
- `release-assets/DATETIMEPICKER-demo-vX.Y.Z.xlsm` demo (required)
- `release-assets/DATETIMEPICKER-user-manual-vX.Y.Z.pdf` user manual (required
  from `v1.2.3`)
- Source archive created by GitHub from the tag

For each artifact:

1. Start from a clean checkout/build location.
2. Use only candidate-controlled inputs.
3. Import the required VBE/VBA source, preserving `.frm`/`.frx` companions.
4. Inject required Open XML package parts separately. For the Ribbon, copy
   `src/ribbon/` into the package's `customUI/` folder unchanged:

   ```text
   src/ribbon/customUI.xml                  -> customUI/customUI.xml
   src/ribbon/_rels/customUI.xml.rels       -> customUI/_rels/customUI.xml.rels
   src/ribbon/images/dp_show_picker.png     -> customUI/images/dp_show_picker.png
   src/ribbon/images/dp_reset.png           -> customUI/images/dp_reset.png
   src/ribbon/images/dp_demo.png            -> customUI/images/dp_demo.png
   src/ribbon/images/dp_today.png           -> customUI/images/dp_today.png
   src/ribbon/images/dp_now.png             -> customUI/images/dp_now.png
   ```

   The package's root relationship must use the Office 2007 extensibility type
   (`http://schemas.microsoft.com/office/2006/relationships/ui/extensibility`)
   for `customUI/customUI.xml`. Office RibbonX Editor does this when the part is
   added as an "Office 2007 Custom UI Part".

   For the add-in, `tools/Build-Addin.cmd` performs steps 1 to 6 and 8, the
   Ribbon part of step 9 and step 11 from a clean checkout. The add-in's
   `ThisWorkbook` code is a candidate input too. It is tracked as
   `src/addin/ThisWorkbook.cls`, and the tool copies it into the workbook's
   document module, because a document module cannot be imported. The tool
   records its evidence in a folder outside the checkout
   ([tools/README.md](tools/README.md#build-the-add-in-and-check-its-ribbon-windows)).
   `tools/Certify-Excel.cmd -Package <file>` performs step 10 on either package
   ([tools/README.md](tools/README.md#run-the-regression-pack-inside-a-built-package-windows)).
   `tools/Build-Demo.cmd` builds the demo workbook the same way, with the demo
   sheet very hidden behind a Start sheet
   ([tools/README.md](tools/README.md#build-the-demo-workbook)).
   From v1.4.0 `tools/Build-Starter.cmd` builds the starter workbook
   ([#338](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/338)): the
   production modules alone, the `ThisWorkbook` code of
   `src/starter/ThisWorkbook.cls`, one **Start here** sheet and no Ribbon
   ([tools/README.md](tools/README.md#build-the-starter-workbook)).
5. Fail the build if a required Ribbon part or referenced custom resource cannot
   be resolved from the candidate-controlled inputs.
6. Compile the VBA project before saving; remember that compilation validates
   VBA, **not** Open XML package completeness.
7. Include the packaged harness required by `tools/vba-projects.json`, including
   the ten `test/M_cDP_Test*.bas` modules and `demo/test/M_DEMO_TEST.bas`, in the add-in and the demo workbook. Removing it or substituting another
   smoke test breaks the certification rule. `check_release.py` cannot detect
   it: the validator checks package names, sizes, hashes, build-machine
   metadata and the recorded results, not the VBA inside the package.
   The starter workbook is the exception by design: it is the clean base for a
   user's own workbook, so it holds no harness. Its evidence is the build's
   checks (step 9), and the same production source runs both packs in the other
   two packages.
8. Remove the build machine's metadata: the save folder, author, sensitivity
   label, document-library and printer data that Excel records on save
   ([#221](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/221)).
   Run `python tools/sanitize_package.py <package> --in-place` on each package
   before it is reopened, tested and hashed. `tools/Build-Addin.cmd` does it for
   the add-in, and `check_release.py` refuses a package that still carries any
   of it. Then stamp each package with its build
   ([#16](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/16)):
   `python tools/stamp_package.py --package <package> --commit <full-sha> --version <x.y.z>`
   adds the commit, version and UTC build time as custom document properties.
   The build tools do it after the metadata removal; from v1.3.0
   `check_release.py` refuses a package whose stamp does not name the release
   commit and version.
9. Reopen the packaged artifact and verify the shipped Ribbon itself: expected
   group/controls are present, all intended custom images render, and each
   enabled Ribbon action dispatches correctly. `tools/Build-Addin.cmd` and
   `Build-Demo.cmd` check this by automation, without asking
   ([#257](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/257)): every
   callback of `customUI.xml` is a public procedure of the package; Show
   Picker's `DP_Show` runs and loads the picker, and `DP_Close` unloads it; the
   demo workbook opens on its Start sheet, its demo sheet can be shown, and its
   **Fill Table Column** button runs a procedure of the package. Whether Excel
   renders the icons cannot be read by automation: steps 4 and 5 check the image
   parts and relationships, and the build evidence says the rendering was not
   observed. `-RibbonCheck` adds the operator's visual check.
   `Build-Starter.cmd` checks that opening the starter starts the picker with no
   extra step, that the picker opens and closes, and that closing the workbook
   leaves no running copy, right-click entry or grid icon in the Excel session.
10. Run both `TST_DP_RunAll` and `TST_DP_RunAll_WithUISmoke` on the add-in and
    the demo workbook.
    Record expected and actual run/suite totals, failures and cleanup failures.
    The harness writes the suites dispatched and completed to `K9:K10` of
    `TST_DP_RESULTS`. `tools/Certify-Excel.cmd -Package <file>` runs both packs
    in the package without saving it and fails if its SHA-256 changes.
11. Record filename, size, and SHA-256.
12. Never edit the artifact after hashing.

The user manual PDF is rendered from `docs/USER_MANUAL.md` at the exact
candidate. Its links to other repository files point at that commit. It has
page numbers, bookmarks, and a table of contents with the page of each section.
The **User manual PDF** workflow (`.github/workflows/user-manual.yml`) renders
it on every push to `main` and the release branches and on every pull request,
and keeps it as the artifact `user-manual-<sha>` for 90 days; `tools/Release.cmd`
publishes the one of the push run on `main` for the candidate. A host whose
browser allows headless printing can also render it locally. Install
Python-Markdown and pypdf from the hash-locked `tools/requirements-docs.txt`
first, then render with headless Chrome or Edge:

```sh
python -m pip install --require-hashes --only-binary=:all: -r tools/requirements-docs.txt
python tools/render_manual.py --html test-results/USER_MANUAL.html --pdf release-assets/DATETIMEPICKER-user-manual-vX.Y.Z.pdf
```

Open the PDF and check every page before you hash it. Record its filename, size
and SHA-256 in the certification record (section 3 of the template).
`check_release.py` validates the packages and the recorded hash, not the
manual's pages.

The Ribbon source above was recovered from the published `v1.2.2` add-in
([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90)). Before that, the repository tracked an Office 2010 `customUI14.xml`
that no release had shipped, and none of the images or the relationship part.
This guide must not encode private/local resource locations as a workaround.

```powershell
Get-FileHash -Algorithm SHA256 .\release-assets\<artifact>
```

```bash
sha256sum release-assets/<artifact>
```

Publish only artifacts promised by the installation guide.

## 8. Validate the evidence before tagging

Integration already happened in section 1. Do not merge or edit the candidate
between final certification and tagging. Prepare the machine-readable record
from the exact tested package bytes, then fill it from the retained logs:

```sh
python tools/check_release.py --prepare --candidate-sha <full-main-candidate-sha> --assets-dir release-assets --output test-results/release-evidence.json
python tools/check_release.py --evidence test-results/release-evidence.json --assets-dir release-assets --static-report test-results/static-checks.json
```

`tools/assemble_release.py` fills the record from the evidence folders instead
([tools/README.md](tools/README.md#assemble-the-record-from-the-evidence-folders));
`tools/Release.cmd` runs it (step 8 of [One command](#one-command)).

From v1.3.0 the validator also needs the [release manifest](#release-manifest),
which `tools/assemble_release.py` writes with the record. For a record filled
by hand, write it from the final record and the files to publish, then
validate both:

```sh
python tools/check_release.py --evidence test-results/release-evidence.json --assets-dir release-assets --write-manifest release-assets/release-manifest.json
python tools/check_release.py --evidence test-results/release-evidence.json --assets-dir release-assets --static-report test-results/static-checks.json --manifest release-assets/release-manifest.json
```

Publish exactly the `release-evidence.json` bytes that were hashed: the
manifest records its SHA-256, so a record edited or re-saved afterwards fails.

Use [the certification template](docs/RELEASE_CERTIFICATION_TEMPLATE.md) alongside
that JSON. Record both per-host environments, standard/UI-smoke counts and all
six manual records. Blank or NOT RUN compile/harness fields block validation.
A manual NOT RUN requires a nonempty reason and named accepting reviewer; it
produces `pass_with_limitations`, not an unqualified pass. Unresolved failures
cannot be accepted as gaps. The validator checks consistency and local hashes,
not whether Excel was actually run or the binary was built from the asserted SHA.

A new commit, including documentation changes, requires a new candidate and
renewed exact-source evidence; package changes invalidate test and hash evidence.

## 9. Create the annotated tag

Tag only the certified commit on `main`.

The tag message is the release's permanent, offline record: it travels with every
clone, while Release pages and issues can be edited later. `tools/assemble_release.py`
writes it from the evidence record as `tag-message.txt`, and `tools/Release.cmd`
creates and pushes the tag from it. By hand, write it into a file outside the
repository, using this template:

```text
vX.Y.Z - <short release title>

Certified at <full 40-character SHA>.
Embedded .xlsm: standard <passed>/<run>, UI smoke <passed>/<run>, Failed=0, CleanupFailures=0.
Packaged .xlam: standard <passed>/<run>, UI smoke <passed>/<run>, Failed=0, CleanupFailures=0.
Refs #<n>, #<n>.
Deviations: none.
Evidence: #<certification issue>.
```

- Use the plain hyphen in the first line, as `v1.2.1` does.
- Copy the totals verbatim from the runner summary lines; never round, infer or
  reuse a previous release's figures.
- `Deviations:` is mandatory. Write `none`, or list each gate that was not run
  (for example `#50 manual matrix not run`). A deviation accepted after tagging
  belongs in the certification issue and the changelog, because the tag cannot
  be changed.
- Keep the file free of credentials, local paths and machine names.

```bash
git switch main
git fetch origin main --tags
git rev-parse <certified-main-sha>
git tag -a vX.Y.Z <certified-main-sha> -F ../tag-message-vX.Y.Z.txt
git show --no-patch --decorate vX.Y.Z
git push origin vX.Y.Z
```

Create the tag from the command line. Creating it from the GitHub Release form
produces a lightweight tag with no message and no tagger.

Before pushing, confirm the tag equals `VERSION`, targets the certified commit,
is annotated (`git cat-file -t vX.Y.Z` prints `tag`), shows the intended message,
and has a matching dated changelog section. Never delete and recreate a public
tag to hide a mistake.

<a id="evidence-record"></a>
## 🧾 Evidence record

Retain at least:

- candidate commit SHA
- `release-evidence.json`, `release-manifest.json` and the validator output
- exact-candidate `static-checks.json` with all thirteen gates and successful main push-run URL
- separate Ribbon-resource command, candidate SHA and successful output
- all six named manual records: `provider-ownership`, `clock-lifecycle`,
  `grid-ownership`, `application-state`, `packaged-entry-paths`,
  `ribbon-image-provenance`; status, detail and accepting reviewer for every gap
- all seven environment fields for the add-in and the demo workbook: `excel`,
  `windows`, `bitness`, `scaling`, `monitors`, `load_mode`, `other_addins`; for
  the starter workbook `excel`, `windows`, `bitness` and `load_mode`
- from v1.4.0, the six package checks of the starter workbook
- supported Excel versions and bitness
- core and UI-smoke results
- artifact SHA-256 hashes
- version and tag
- previous release tag
- release-preparation pull request
- artifact filenames and sizes
- validation timestamps
- known deviations and approving reviewer

A release note summarizes evidence; it does not replace it.

<a id="release-manifest"></a>
### Release manifest

From v1.3.0 every release publishes `release-manifest.json` next to its files
([#16](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/16)). It binds
the published files to the commit they were built and certified from.
`tools/check_release.py` (`release_manifest`) computes it, and validation
recomputes it and refuses any difference. Schema version 1:

| Field | Content |
| --- | --- |
| `schema_version` | `1` |
| `hash_algorithm` | `sha256`: every `sha256` below is a lowercase hexadecimal SHA-256 of the exact bytes |
| `candidate_sha`, `version`, `tag` | The certified commit, `VERSION` at that commit, and `vX.Y.Z`; equal to `release-evidence.json` |
| `configuration` | `packaged-hosts`, the `tools/vba-projects.json` configuration the add-in and the demo workbook are built from. The starter workbook uses the `starter` configuration, which must list exactly the `src/` modules of `packaged-hosts` |
| `inputs` | One entry per tracked file under `src/`, `demo/`, `test/` and `tools/`, plus `.gitattributes`, `VERSION` and `.github/scripts/check-ribbon-resources.py`, sorted by `path` |
| `assets` | One entry per published file but the manifest itself: the add-in, the demo workbook, from v1.4.0 the starter workbook, the user manual PDF and `release-evidence.json`, sorted by `filename` |

Each `inputs` entry has `path`, `size`, `sha256` and a `role`:

| Role | Files |
| --- | --- |
| `vbe-import` | The modules, classes and forms the configuration imports through the VBE, with each form's `.frx` |
| `document-module` | `src/addin/ThisWorkbook.cls` and, from v1.4.0, `src/starter/ThisWorkbook.cls`, each written into its package's own workbook module, never imported |
| `package-part` | `src/ribbon/`, copied into the package as Open XML parts; `part` names the part (`customUI/...`) |
| `tooling` | `tools/` and the Ribbon resource check: the build, certification and release tools |
| `other` | Everything else, such as `VERSION`, `.gitattributes` and `src/public-surface.json` |

An input's bytes are those of a fresh checkout of the candidate: line endings
as its `.gitattributes` sets them (CRLF for VBA source, Windows scripts and the
Ribbon XML). That is what the builds read, and what a clone at the tag gives a
user on any platform. The validator also opens the packages. It requires the
`customUI/` parts of the add-in and the demo workbook to be exactly the
`package-part` inputs, the starter workbook to have none, and every package's
build stamp (`docProps/custom.xml`, written by `tools/stamp_package.py`) to
name `candidate_sha` and `version`. The stamp is diagnostic: it lets anyone
holding a file see which build it came from, but only the hashes bind bytes.

Each `assets` entry has `role` (`addin`, `demo`, `starter`, `user-manual`, `evidence`),
`filename`, `size` and `sha256`. The manifest's own SHA-256 is in the
release notes' download table. These hashes bind the recorded evidence to
exact bytes. They do not prove that a binary was built from the source (Office
builds are not reproducible), and all of them are published by the same
GitHub account. [SECURITY.md](SECURITY.md#verify-a-download) shows how a user
checks a download.

## 10. Publish the GitHub Release

Create the release from the annotated tag and include:

1. User-facing summary and highlights.
2. Upgrade or migration notes.
3. Supported platform statement.
4. Known limitations.
5. Installation link.
6. Asset table with SHA-256 hashes.
7. Full changelog comparison link.
8. Security-reporting link.

Upload the already-hashed artifacts, `release-evidence.json` and
`release-manifest.json`. Do not rebuild between tagging and upload. `tools/assemble_release.py` writes the notes
(`release-notes.md`): the dated CHANGELOG section, the downloads with SHA-256,
both packs on the add-in and the demo workbook, the starter workbook's checks,
the environment, the manual checks and the deviations. Add any upgrade notes or highlights by editing the CHANGELOG section
before the candidate is frozen, not the generated file.

Publishing the release starts `release-check.yml` on its own. It takes the
candidate from the tag and the record from the `release-evidence.json` asset,
retrieves the successful main push-run static report, the published
packages, the PDF and the published manifest, then validates the annotated
tag, the downloaded hashes and the manifest. It can also be
dispatched by hand with `candidate_sha` and the completed JSON. Retain its
report and disclose any accepted manual limitations.

## 11. Verify after publication

| Check | Result |
| --- | :---: |
| Tag resolves to the certified SHA | ☐ |
| `VERSION` and changelog match the tag | ☐ |
| Assets download and hashes match `release-manifest.json` | ☐ |
| Installation links and examples work | ☐ |
| Packaged artifact opens and passes its smoke test | ☐ |
| Packaged Ribbon is present; intended custom images render and callbacks dispatch | ☐ |
| Source archive contains expected VBA **and Open XML/Ribbon resource inputs** | ☐ |
| Default branch is ready for the next Unreleased cycle | ☐ |
| Wiki prepared in section 4 is published, with stamps naming the release and the certified SHA | ☐ |

Publish the wiki only after the GitHub Release exists. Set each changed page's
`Reviewed commit` to the certified SHA. On a page with a targeted review, mark
that SHA `(targeted update)` and keep the earlier `full review at` commit in the
same stamp, so the page does not claim a full review it did not have. Push the
wiki clone, then open each changed page and `UPDATE_NOTES` on GitHub and check
the stamps. Record the wiki commit in the certification record.

Do not announce broad availability until these checks pass.

## 🧯 Recovery

### Before tag publication

Fix the branch or pull request, update evidence, and rerun affected gates. Rebuilding invalidates the prior hash and packaged-test result.

### After tag, before GitHub Release

Pause publication and document the correction. Prefer a new patch candidate whenever the tag may have propagated.

### After public release

Do not silently replace assets or move the tag.

- Mark a dangerous release clearly and remove assets only for user safety.
- Publish a corrected patch with a new tag.
- Record the problem and remedy in the changelog.
- Use [SECURITY.md](SECURITY.md) for vulnerabilities.
- Preserve evidence explaining what users received.

## ☑️ Final maintainer checklist

| # | Gate | Done |
| ---: | --- | :---: |
| 1 | Scope frozen, diff reviewed and preparation integrated into main | ☐ |
| 2 | Version surfaces synchronized | ☐ |
| 3 | Changelog finalized | ☐ |
| 4 | Installation verified cleanly | ☐ |
| 5 | Static checks pass | ☐ |
| 6 | Excel certification passes | ☐ |
| 7 | Artifacts built and packaged-tested | ☐ |
| 8 | Hashes and evidence recorded | ☐ |
| 9 | Evidence validated against the exact certified main SHA | ☐ |
| 10 | Annotated tag targets certified main SHA | ☐ |
| 11 | GitHub Release published | ☐ |
| 12 | Post-publication checks pass | ☐ |
| 13 | Wiki reviewed against the candidate and published after the release | ☐ |
| 14 | Release tracker audited before integration and the result recorded | ☐ |

## 📚 Related documents

- [README.md](README.md) — project overview
- [INSTALLATION.md](INSTALLATION.md) — deployment and removal
- [CONTRIBUTING.md](CONTRIBUTING.md) — change and review workflow
- [CHANGELOG.md](CHANGELOG.md) — release history
- [SECURITY.md](SECURITY.md) — supported versions and private reporting
- [VERSION](VERSION) — authoritative version
- [LICENSE](LICENSE) — Apache 2.0 license

---

**Release principle:** certify one exact source revision, build from it once, and publish only evidence-backed artifacts derived from it.
