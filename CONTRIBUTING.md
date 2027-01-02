<div align="center">

# 🤝 Contributing to VBA Date / Time Picker

### Safe, source-first Date / Time Picker contributions for Excel VBA

[![Contributions](https://img.shields.io/badge/Contributions-Welcome-2ea44f?style=flat-square)](#ways-to-contribute)
[![Conduct](https://img.shields.io/badge/Conduct-Required-6f42c1?style=flat-square)](CODE_OF_CONDUCT.md)
[![Security](https://img.shields.io/badge/Security-Private_reporting-d73a49?style=flat-square)](SECURITY.md)
[![Workflow](https://img.shields.io/badge/Workflow-Source--first-0969da?style=flat-square)](#source-first-vba)
[![License](https://img.shields.io/badge/License-Apache_2.0-217346?style=flat-square)](LICENSE)

<br>

**Focused scope · Reviewable source · Reproducible evidence · Honest limitations**

<br>

[Start here](#start-here)
&nbsp;·&nbsp;
[Workflow](#development-workflow)
&nbsp;·&nbsp;
[VBA rules](#source-first-vba)
&nbsp;·&nbsp;
[Validation](#validation-and-evidence)
&nbsp;·&nbsp;
[Pull requests](#pull-requests)

</div>

---

Thank you for helping improve **VBA Date / Time Picker**.

Contributions are welcome when they strengthen correctness, clarity,
maintainability, compatibility, documentation, tests, or reproducibility. The
standard is not simply that a change works once: another person must be able to
review it, reproduce the evidence, and understand its operational boundaries.

Participation is governed by the [Code of Conduct](CODE_OF_CONDUCT.md).
Report suspected vulnerabilities privately under [SECURITY.md](SECURITY.md);
never disclose sensitive details in a public issue or pull request.

---

<a id="start-here"></a>

## 🧭 Start here

Before opening work:

1. Read the README, this guide, the [Code of Conduct](CODE_OF_CONDUCT.md),
   [Security Policy](SECURITY.md), and [CHANGELOG.md](CHANGELOG.md).
2. Search open and closed issues and pull requests for related work.
3. Open an issue before a non-trivial feature, public-API change, dependency,
   architectural change, compatibility break, or broad refactor.
4. Agree the observable contract and validation approach before implementation.
5. Keep credentials, personal/client data, proprietary workbooks, and restricted
   reference material out of the repository.

Small documentation corrections and narrowly obvious fixes may go directly to a
focused pull request.

> [!IMPORTANT]
> Do not reintroduce implicit whole-table-column writes, blanket event enabling,
> stale full-style restoration, or uncoordinated runtime registration. These are
> compatibility and data-safety boundaries, not implementation preferences.

---

<a id="ways-to-contribute"></a>

## 🌱 Ways to contribute

| Contribution | Good first action |
|---|---|
| 🐛 Reproducible defect | Open an issue with minimal inputs, expected behavior, observed behavior, and environment. |
| ✨ Feature or API change | Open an issue describing users, contract, alternatives, compatibility, and validation. |
| 🧪 Tests or reference evidence | Explain provenance, independence, precision, coverage, and expected failure detection. |
| 📖 Documentation | Identify the affected behavior and keep examples executable and current. |
| ⚙️ Repository/tooling | Explain developer impact, failure behavior, portability, and maintenance cost. |
| 🔐 Security concern | Follow [SECURITY.md](SECURITY.md); do not open a public report. |
| 💬 Usage question | Use the repository's supported discussion or issue channel without sensitive data. |

A proposal may be adapted, deferred, or declined when it is out of scope,
duplicates an existing capability, weakens a contract, or creates maintenance
cost disproportionate to its benefit.

---

## 📁 Repository model

This is a **source-first Excel UI component**. The Git diff, not an opaque workbook, is
the review artifact.

| Location | Purpose |
|---|---|
| `src/` | Authoritative production modules, classes, UserForm text, `.frx` resources, and RibbonX |
| `test/` | Regression and host-lifecycle tests |
| `demo/` | Demo source and deterministic workbook builders |
| `docs/` | Release certification template; optional detail checklists for the issue forms |
| `tools/` | Static checks and release/evidence tooling |

The README and current tree are authoritative if a listed optional directory is
not present.

---

<a id="development-workflow"></a>

## 🌿 Development workflow

1. Fork or clone the repository and start from the active release branch
   (`release/vX.Y.Z`, see [Release branches](#release-branches)).
2. Create a short, focused branch such as `fix/clear-description`,
   `feat/clear-description`, `docs/clear-description`, or
   `test/clear-description`.
3. Reproduce the existing behavior before changing it.
4. Define the intended contract, affected callers, compatibility impact, and
   evidence plan.
5. Make the smallest coherent source change; do not mix unrelated formatting,
   refactoring, generated files, or cleanup.
6. Compile and run the relevant static, regression, host, and manual checks.
7. Re-export changed VBA components and review the complete text/binary diff.
8. Update documentation and release notes required by the change.
9. Push the branch and open a pull request with evidence and limitations.

Use topic branches and reviewed pull requests for changes. `main` receives
release work only through an integration pull request.

<a id="release-branches"></a>

### Release branches and pull-request types

Work for the next release collects on `release/vX.Y.Z` (currently
`release/v1.4.0`); `main` receives it only through an integration pull request.
Four kinds of pull request follow from that:

| Pull request | From → into | Issue reference | Merge method |
|---|---|---|---|
| Task | topic branch → release branch | `Resolves #N` when the PR meets all the issue's acceptance criteria, otherwise `Refs #N` | Squash |
| Integration | release branch → `main` | `Refs #N` only | Merge commit |
| Sync | branch at `main` → release branch | none | Merge commit |
| Dependabot | Dependabot branch → release branch | none | Merge commit |

- **Task pull requests** carry one focused change. GitHub closes issues only
  when a closing keyword merges into the default branch, so `Resolves #N` on a
  release branch closes nothing: the maintainer closes the issue by hand once
  the change is verified against the original symptom.
  Keep closing keywords out of commit messages, including the squash commit:
  GitHub also closes an issue when a commit whose message carries a closing
  keyword reaches `main`, which the integration merge would do. Commits use
  `Refs #N`; if a squash message would carry `Resolves`, `Closes` or `Fixes`,
  edit it before merging.
- **Integration pull requests** bring the release branch into `main`. They use
  `Refs #N`, never a closing keyword, so merging them does not close issues
  whose verification is still pending. Use a merge commit so the task history
  stays intact. The repository deletes a merged head branch, so recreate the
  release branch from `main` right after the merge if work continues on it.
  When the release branch is deleted, GitHub moves every open pull request
  that targeted it to `main`. After recreating it, check open pull requests
  and set each one's base back to the release branch.
- **Sync pull requests** are needed only when `main` contains commits the
  release branch lacks. Recreating the release branch at the integrated `main`
  SHA already synchronizes it; do not open an empty sync PR. If a later
  integration leaves a surviving release branch behind, open a sync PR from a dedicated branch that
  points at `main` (for example `chore/sync-main-into-v1.2.3`), not from
  `main` itself, so that any conflict resolution is committed on that branch and
  never on `main`.
- **Dependabot** opens its pull requests against the branch named by
  `target-branch` in `.github/dependabot.yml`. That value must name the active
  release branch for every ecosystem. Update it in the same pull request that
  opens the next release branch; GitHub reads the file from the default branch,
  so the change takes effect once it is integrated into `main`.

### Commit discipline

Write imperative, specific subjects, normally in this form:

```text
fix: preserve formulas during write-back
feat: add configurable date bounds
test: cover cleanup after initialization failure
docs: clarify supported Office environments
chore: harden repository validation
```

Keep commits reviewable. Reference the issue when one exists. Do not include
secrets, private links, generated attribution boilerplate, or unverifiable test
claims in commit messages.

---

<a id="source-first-vba"></a>

## 📦 Source-first VBA

Exported source is authoritative.

- Use `Option Explicit`.
- Preserve the repository's VBE export metadata, module names, encoding, and
  line-ending policy.
- Match `.bas`, `.cls`, and `.frm` filenames to their component identity.
- Keep every required `.frm` / `.frx` pair together; treat `.frx` as binary.
- Do not edit a binary form resource as text.
- Do not use a workbook or add-in as the only record of a code change.
- Do not commit Office lock files, recovery copies, local exports, test output,
  or generated binaries unless the repository explicitly designates them as
  source.
- Qualify workbook, worksheet, range, and application references.
- Avoid implicit active-workbook, active-sheet, selection, and default-member
  dependencies.
- Keep `On Error Resume Next` scopes narrow and intentional.
- Preserve useful diagnostic context and clean up on success and failure.
- Avoid new references, APIs, dependencies, or platform assumptions until their
  support and deployment impact is agreed.

### Procedure-local error handling

VBA `On Error` state is **procedure-local**. A called routine cannot arm,
disable, or replace its caller's handler. Do not re-arm a caller's handler after
a call merely because the callee uses `On Error Resume Next`, `On Error GoTo 0`
or its own labelled handler.

Re-arm only when the **current procedure** changed its own error mode and still
needs labelled handling afterwards. A typical temporary suppression therefore
has this shape:

```vb
On Error Resume Next
' narrowly scoped operation that may fail
Err.Clear
On Error GoTo ProcedureFail
```

The final `On Error GoTo ProcedureFail` is required because this procedure
changed its own mode, not because another procedure was called.

If an error must survive cleanup or an error-mode change, capture
`Err.Number`, `Err.Source` and `Err.Description` **before** any `On Error`
statement or `Err.Clear` that would reset the live `Err` object. Preserve the
primary non-zero error and causal description; cleanup diagnostics are
secondary and must not replace the original failure.

This rule is regression-locked by the harness under
[#32](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/32).

### Public contracts and compatibility

Treat documented procedures, functions, classes, enums, parameters, defaults,
return values, errors, side effects, workbook formats, and supported platforms
as contracts.

A contract-changing contribution must:

1. identify affected callers and migration needs;
2. explain what changes and what remains unchanged;
3. add or update regression coverage;
4. update user-facing documentation and examples; and
5. state whether the release impact is patch, minor, or major.

Do not make an internal helper public merely to simplify a test. Use an explicit
test seam where the project supports one.

### Public invocation channels

For every technically public routine, distinguish direct VBA calls from Excel
macro entry points. Alt+F8 and assigned controls require a parameterless public
`Sub`; Ribbon `onAction`, `Application.OnKey`, `Application.OnTime`,
`Application.Run`, CommandBars and Shape callbacks each have their own signature
and name-resolution contracts. A signature change must state which channels
remain supported and add coverage for them.

### Public surface manifest

[`src/public-surface.json`](src/public-surface.json) classifies every public
declaration in a production standard module exactly once:

- `supported`: consumer contract covered by Semantic Versioning;
- `callback`: public only because RibbonX, `OnAction`, `OnKey` or `OnTime`
  resolves it by name;
- `internal`: implementation surface, including test seams and maintenance
  helpers documented for manual recovery.

A pull request that adds, removes or changes a public declaration updates the
manifest in the same change; `tools/check_public_surface.py` fails otherwise.
Changing a `supported` entry is a compatibility decision: state the release
impact and record it in `CHANGELOG.md`. Keep new helpers `Private` unless
another component genuinely needs them, and never classify a `*_Test_*` seam as
anything but `internal`.

A procedure named in the documentation carries `docs_contract` in the
manifest: the Updated date of the code its claims were last checked against
(for a facade wrapper, the later of the wrapper's and its `_Impl`'s). A change
that moves Updated makes `tools/check_public_surface.py` list every Markdown
line naming the procedure; re-read those claims, correct them, and set
`docs_contract` to the new date in the same pull request. `CHANGELOG.md` is
history and is not checked.

`M_DatePicker` is the non-private facade: supported declarations, the public
types and enums they use, and callbacks live there. Every other production
standard module must start with `Option Private Module`, which keeps its public
procedures out of other projects and out of the macro dialog. An internal
parameterless `Sub` in a non-private module is reachable from Alt+F8; the
manifest records the issue that hides it in `pending`.

The facade holds nothing else: no `Declare`, constant, variable, private
member or logic. Each wrapper is one statement that calls `<Name>_Impl` in a
private module, qualified with the module name, for example
`M_DP_Picker.DP_Show_Impl`. Calls flow one way, from the facade to the private
modules: internal code (other modules, the form and the classes) calls the
`_Impl` procedure, never the wrapper. Callback names registered with Excel
are strings that name the facade procedure. The `ThisWorkbook`
code of the packages, under `src/addin/` and `src/starter/`, is a host and calls
the supported API like any other.
To add a supported procedure, write the implementation as `<Name>_Impl` in the
private module, add the wrapper to the facade, and classify both.

The private standard modules form an acyclic dependency graph
([#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24)). A module
that needs a constant or helper every layer uses puts it in the leaf module
`M_DP_Shared`; a procedure that must coordinate several modules lives in an
orchestration module above them, as the setting setters do in
`M_DP_SettingsApply`, rather than adding a call back down the graph. A private
module names only the facade's enums, enum members and types. A public module
variable is written only by the module that declares it; other components call
one of its procedures, as the settings panel calls `M_Settings_Store*`. Forms,
classes and `ThisWorkbook` are the UI and event layer and stay outside the
graph. `tools/check_module_deps.py` fails on a cycle, a facade call from a
private module, or a foreign write.

Production source never names a `demo/` module or its public declarations in
code: `tools/check_source.py` fails if it does
([#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86)). The Ribbon
demo command runs the demo package by name through `Application.Run`, and the
names it runs are listed under `demo_targets` in the manifest with the `demo/`
module that must declare them.

A runtime label hook names its click handler and action as strings, so the
compiler cannot check them. `cDatePickerLabelHook.Initialize` checks a click
binding against the label action registry in `M_DP_FormBridge`
([#28](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/28)). A new
action handled by `UF_PickerPanel_HandleAction` goes into that registry in the
same change: `tools/check_source.py` fails when the router and the registry
differ, when the form lacks a hover or drag member the hook calls, or when a
hook the form creates is not stored in a hook collection.

`Application.OnKey` is an explicit ownership exception. Excel exposes no getter
for the predecessor binding. The DatePicker may remove only the binding it
installed and can restore normal Excel handling, but it must never claim to
capture or restore an unknown third-party predecessor.

### Excel state ownership

Assume these surfaces belong to the caller or host unless the project explicitly
owns them:

```text
Application.Calculation
Application.EnableEvents
Application.ScreenUpdating
Application.DisplayAlerts
Application.StatusBar
active workbook / worksheet / selection
window styles, shortcuts, timers, names, links, connections, and shapes
```

Capture state before changing it. Restore only state the component successfully
changed and still owns. Cleanup must not conceal the original failure.

---

## 🧩 Project engineering contract

| Area | Required behavior |
|---|---|
| **Source/binary boundary** | Track exported source and the required `UF_DatePicker.frx` companion; do not commit generated demo workbooks or add-ins. |
| **Runtime ownership** | Acquire the process-visible provider lease before shared registration; do not let providers dismantle one another's resources. |
| **Write-back** | Keep ordinary selection single-cell unless broad scope is explicit; ensure preview and application agree. |
| **Formula safety** | Preserve formulas by default; array formulas remain non-overridable and ordinary overwrite requires explicit opt-in. |
| **Application state** | Preserve caller-owned events, shortcuts, timers, context menus, shapes, active objects, and settings namespaces according to their contracts. |
| **Native windows** | Use bitness-safe declarations, distinguish valid zero returns from errors, and restore only style bits the component owns. |

---

<a id="validation-and-evidence"></a>

## 🧪 Validation and evidence

Validation must be proportional to risk and reproducible from the exact source
under review.

- Compile the complete VBA project.
- Run `TST_DP_RunAll` for production changes. On Windows,
  `tools/Certify-Excel.cmd` builds a workbook from the checkout, compiles it
  and runs the pack in one step, and writes an evidence folder you can attach
  ([tools/README.md](tools/README.md#run-the-regression-pack-in-excel-windows)).
- Run `TST_DP_RunAll_WithUISmoke`, `DP_Show`, and `DP_Close` for form/UI changes.
- Exercise affected provider-lease, write-back, formula, keyboard, timer, settings, and recovery paths.
- For native-window changes, test a real supported Windows host and the applicable 32/64-bit behavior.
- Record exact commit, Excel/Windows/Office bitness, test verdict, skipped paths, and cleanup result.

A source regression pass does not by itself certify a packaged `.xlam` or demo workbook. Release evidence must establish the relationship among the tested source, rebuilt asset, artifact hash, release notes, and tag.

A release is built, certified and recorded in this order, all at one frozen
commit: build the packages from it (`tools/Build-Addin.cmd`,
`tools/Build-Demo.cmd`, `tools/Build-Starter.cmd`); run both packs on the source
and inside the built add-in and demo workbook (`tools/Certify-Excel.cmd`, with
`-Package`); assemble
`release-evidence.json` and `release-manifest.json` from those results and the
tested bytes (`tools/assemble_release.py`); tag and publish; download the
release again and verify it. `tools/Release.cmd` runs the whole chain
([RELEASING.md](RELEASING.md#one-command)). A package rebuilt or edited after
its test is a different, uncertified file, and a new commit needs new builds
and certification: the tools refuse results from another commit, a dirty
checkout or a changed file. The [release manifest](RELEASING.md#release-manifest)
records the SHA-256 of every source, test and tool file of the commit and of
every published file, and [SECURITY.md](SECURITY.md#verify-a-download) shows
how a user checks a download against it.

### Evidence principles

- Test the behavior, not only the implementation path.
- Add a permanent regression for every corrected defect.
- Include ordinary, boundary, invalid-input, error, and cleanup paths.
- Use an independent source for expected numerical results.
- State skips and unavailable environments explicitly; a skipped check is not a
  pass.
- Do not claim compatibility, accuracy, performance, or certification beyond
  what was actually observed.
- Treat cleanup failures and incomplete runs as failures.
- Never generate expected values with the implementation under test.

### Suggested evidence block

```text
Source
------
Commit / tag:
Files or components changed:

Environment
-----------
Excel:
Office bitness:
Operating system:
Locale / date system:
Deployment or host:

Checks
------
Compile:
Static checks:
Focused tests:
Full regression:
Manual / UI / platform checks:
Cleanup:

Evidence
--------
Independent reference and version:
Inputs / workload:
Tolerance or acceptance rule:
Expected:
Observed:
Worst discrepancy / dispersion:

Limitations
-----------
Skipped or unverified:
Follow-up:
```

Remove non-applicable fields, but do not omit a material limitation.

---

## 📖 Documentation and release notes

Installation or packaging changes must keep [INSTALLATION.md](INSTALLATION.md) current. Release preparation must follow [RELEASING.md](RELEASING.md).

Update the README, affected wiki/contract pages, examples, installation/recovery guidance, and the `[Unreleased]` section of `CHANGELOG.md` for user-visible changes.

The wiki is a separate repository, so a pull request cannot change it. When a change makes a wiki page wrong or incomplete, name the page and what changes in the pull request description. The maintainer reviews those pages against the frozen release branch and publishes them after the GitHub Release ([RELEASING.md](RELEASING.md), sections 4 and 11).

Keep issue and pull request text accurate as work lands: ticked criteria need evidence, and links and the `blocked` label must match the current state. The maintainer audits the release tracker before every release ([RELEASING.md](RELEASING.md#audit-the-release-tracker)).

Documentation must say:

- what users can rely on;
- inputs, outputs, defaults, side effects, and failure behavior;
- supported and untested environments;
- installation or migration steps;
- numerical or platform assumptions; and
- any known limitation introduced or exposed by the change.

Do not edit a released version or tag merely to describe unreleased work. Release
numbers, artifacts, hashes, and dates belong to the repository's release
workflow.

---

## 🔐 Security, privacy, and provenance

- Follow [SECURITY.md](SECURITY.md) for vulnerability reports.
- Use synthetic, anonymized, or explicitly redistributable examples and data.
- Remove names, email addresses, account identifiers, workbook properties,
  document metadata, credentials, tokens, private URLs, and machine-specific
  paths.
- Verify the license and redistribution rights of copied code, formulas,
  reference tables, images, and generated material.
- Cite material algorithms and external reference data precisely enough for a
  reviewer to verify them.
- You remain responsible for the correctness, licensing, security, and
  reviewability of tool-assisted contributions.

---

<a id="pull-requests"></a>

## 🚀 Pull requests

A pull request should answer:

```text
What problem does this solve?
What observable contract changes?
What remains compatible?
How was it validated from this exact source?
What evidence is independent?
What remains unverified?
```

### Checklist

```text
[ ] Scope is focused and the related issue is linked
[ ] Public API, compatibility, and release impact are assessed
[ ] Exported VBA source and required binary companions are synchronized
[ ] Relevant compile, static, regression, and manual checks are recorded
[ ] Numerical/performance evidence is independent and reproducible where relevant
[ ] Error, boundary, recovery, and cleanup paths are covered
[ ] Caller-owned Excel state and platform/bitness concerns are addressed
[ ] README, contracts, examples, and release notes are updated
[ ] No confidential, restricted, generated, or accidental binary content is added
[ ] Unverified environments and skipped checks are stated plainly
[ ] Final diff contains no unrelated formatting or local artifacts
[ ] The final head is covered by a recorded review (see Final-head review)
```

Reviews may request changes to scope, tests, contracts, compatibility,
documentation, or evidence. Discussion must remain technical and respectful
under the [Code of Conduct](CODE_OF_CONDUCT.md).

---

## 🤝 Review and maintainer decisions

Reviewers evaluate correctness, safety, maintainability, compatibility,
evidence, documentation, and fit with the project's direction. Approval of an
idea does not guarantee acceptance of every implementation detail.

The maintainer may edit, squash, defer, or decline a contribution to protect the
coherence and supportability of the project. Contributors will be credited
through Git history and release notes where appropriate.

<a id="final-head-review"></a>

### Final-head review

A review covers the commit it read, not the pull request. Before merging:

1. Note the pull request's current head SHA.
2. If no completed review covers that SHA, request a new review. A review of an
   earlier head does not cover commits pushed after it.
3. Fix or answer every finding. A finding left open needs a written reason.
4. After any push, including a fix for a review finding or a merge of the base
   branch, go back to step 1.
5. Record in the pull request the reviewed head SHA, a link to the review, and
   the static-checks result for that SHA, using the **Final-head review** table
   in the pull-request template.

Merge only when the recorded SHA is the head being merged, and only when no
review of it is still running.

**Mark a draft ready before the final review, not just before the merge.**
Marking a draft pull request ready for review starts a new automated review of
its head on its own. If the pull request is marked ready and merged at once,
that review posts on the merged head, and its findings are easy to miss: in
v1.3.0 nine findings, one of them a P1, arrived this way one or two minutes
after the merge (#301). So, for a draft:

1. Mark the pull request ready for review when the head is final. This starts
   the review; no separate request is needed for that head.
2. Wait until every review of that head has finished, including any requested
   earlier, and handle its findings as in steps 3–4 above.
3. Fill the **Final-head review** record and merge.
4. After the merge, look at the pull request once more for review threads that
   arrived late, and handle any as a follow-up.

**Exception for bot pull requests.** Dependabot and other automated pull
requests that only bump a pinned dependency need no review record. Instead,
check the diff, confirm that each new pin matches its upstream release tag, and
require CI to pass on the head being merged.

**Exception for an unchanged sync pull request.** A sync pull request (a branch
at `main` into the release branch) needs no new automated review when all of
these hold:

- its head is the integration merge commit on `main`;
- its diff against the release branch is empty;
- the integration pull request's final-head review covered the same tree.

Its **Final-head review** record then names that integration review, and CI
still runs on its head. A sync pull request that changes any file is reviewed
as usual. A renewed review after a rebase or a merge of the base branch is
never skipped, because newly merged code can still conflict in meaning.

---

## 📄 Licensing

By contributing, you agree that your contribution is licensed under the
repository's [Apache License 2.0](LICENSE). You must have the right to submit every
part of the contribution, including code, tests, data, images, and generated
material.

---

## 👤 Maintainer

Maintained by **Daniele Penza**.

For ordinary contributions, use GitHub issues and pull requests. For sensitive
security matters, use the private channel in [SECURITY.md](SECURITY.md).

---

### Contribution principle

> Make the contract explicit, keep the diff focused, and leave evidence another
> person can reproduce.

## Portable checks

Before submitting changes, run `python tools/check.py` from the repository root.
If you change Python under `tools/` or `.github/scripts/`, also run `ruff check`
and `mypy`.
See [tools/README.md](tools/README.md) for requirements, report locations and
release evidence commands. Static checks do not replace Excel regression runs.
