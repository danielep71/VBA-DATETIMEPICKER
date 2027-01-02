# DateTimePicker tooling

Requirements: Git, Python 3.11+ and Node.js 24 LTS on PATH. No Python packages or
Excel installation are needed for these checks. CI runs them on Python 3.13
and runs the tooling tests on 3.11, the documented minimum. Run from the
repository root:

```sh
python tools/check.py
```

This runs source/Ribbon/form integrity, the public-surface classification,
procedure-scoped jump checks, conditional declarations, whitespace, Markdown
links and anchors, label fixtures and the tooling's negative tests.
Reports and logs go to ignored `test-results/`. Findings return a nonzero exit
code. CI uses `python tools/check.py --ci`, checking committed whitespace and
requiring a clean tree; PR runs also supply `--base <base-sha>`.
Both modes read tracked VBA from the working tree. Local results explicitly
record dirty state and cannot be used as clean committed release evidence.

The static workflow's last job, **Static checks complete**, waits for every
other job of the workflow and passes only when each of them succeeded; a
skipped, cancelled or failed job fails it. It is the status check to require
on `main`, because GitHub reads a required check that was skipped as passing.
`tools/test_workflow_triggers.py` keeps its `needs` list complete.

The static workflow also runs checksum-pinned actionlint. CodeQL analyzes the
Python and JavaScript tooling and the workflow files, not VBA. PR analysis is
read-only. None of these checks compiles VBA, executes Excel or proves 32-bit
runtime compatibility.

## Python lint and type checks

Ruff and strict mypy check `tools/` and `.github/scripts/`, configured in
`pyproject.toml`. The static workflow installs them from the hash-locked
`tools/requirements-lint.txt` (wheels only) and runs both before the gates.
`check.py` itself still needs no Python packages. To run them locally:

```sh
python -m pip install --require-hashes --only-binary=:all: -r tools/requirements-lint.txt
ruff check
mypy
```

To change a version, edit `tools/requirements-lint.in` and regenerate the lock
with pip-tools from `tools/`, on the CI Python version:

```sh
pip-compile --generate-hashes --allow-unsafe --strip-extras --no-emit-index-url \
  --output-file requirements-lint.txt requirements-lint.in
```

Dependabot proposes updates to the lock weekly. Suppressions must be
line-scoped (`# type: ignore[code]`, `# noqa: CODE`) with a reason; there are
none today.

## Module dependencies

```sh
python tools/check_module_deps.py --root .
```

A `check.py` gate ([#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24)).
It reads the tracked production components, strips comments and string
contents, and fails when:

- the private standard modules under `src/modules/` have a dependency cycle (a
  module depends on another when it names one of its public declarations; the
  facade named in `src/public-surface.json` is left out of the graph);
- a private module names a facade procedure instead of its `_Impl`;
- a production component writes a public variable that another standard
  module declares.

Forms, classes and the two `ThisWorkbook.cls` files (`src/addin/`,
`src/starter/`) are the UI and event layer:
their writes are checked, but they are not part of the graph. The JSON report
lists each module's dependencies.

## Public surface

```sh
python tools/check_public_surface.py --root .
```

A `check.py` gate. `src/public-surface.json` classifies every public
declaration in a production standard module once, as `supported`, `callback`
or `internal`, and records its signature and invocation channels. The gate
reparses the source once per conditional-compilation environment that
`check_vba_conditionals.py` models (VBA6 and VBA7, 32- and 64-bit), so every
`#If` variant of a declaration is compared (an enum or type whose ordered
member list differs between variants records each list under
`member_variants`), and fails when:

- a public declaration is unclassified, or a manifest entry no longer exists;
- a signature, enum or type member list differs from the manifest (for a
  supported or callback symbol this is reported as an incompatible change);
- a channel it can compute disagrees with the manifest: `macro-dialog`
  (parameterless public `Sub` outside an `Option Private Module` module),
  `ribbon-onaction` (`src/ribbon/customUI.xml`), by-name dispatch through
  `M_GetQualifiedMacroName`, `OnAction`, `OnKey`, `OnTime` or
  `Application.Run` string literals, and references from other production
  components, `test/` and `demo/`;
- a callback is orphaned or unbound, including any `IRibbonControl`
  procedure without a Ribbon binding;
- a test seam (`*_Test_*`) is not internal, an internal Alt+F8 entry point has
  no `pending` issue, or a supported signature uses a type or enum that is not
  supported;
- the facade uses `Option Private Module`, another production standard module
  does not, or an exposed class or document module declares public members;
- the facade declares anything other than public enums, public types and
  wrappers, or a wrapper is not one statement delegating to
  `<private module>.<Name>_Impl`;
- a production component other than the facade and the package hosts
  (`src/addin/`, `src/starter/`) calls a facade wrapper instead of its `_Impl` procedure;
- the `public-surface:supported` or `public-surface:callback` list in
  `README.md` differs from the manifest.
- a tracked Markdown file other than `CHANGELOG.md` names a project symbol
  (prefix `DP_`, `M_`, `TST_`, `Ribbon_`, `UF_`, `gDP_`, `mDP_`, `cDP_`, or
  `cDatePicker`) that is not in the code of `src/`, `test/` or `demo/` (#15).
  Comments do not count as code; string literals do. `Name*` must match at
  least one name; a name followed by a lower-case file extension is a file
  name and is left to the link gate. Both parts of `Module.Member` are
  checked; URLs and Markdown link targets are skipped. Names compare
  case-insensitively, as VBA resolves them; an all-lower-case token such as
  `dp_show_picker` is a resource id and is skipped. Markdown emphasis
  (`*Name*`, `**Name**`, `_Name_`) is not part of a name.
- a manifest procedure named in that Markdown has no `docs_contract`, or its
  `docs_contract` is not the date of its current contract (#15, criterion 9).
  The contract date is the procedure's Updated date; for a facade wrapper, the
  later of the wrapper's and its `_Impl` procedure's (with `#If` variants, the
  latest). The finding lists every line naming the procedure: re-read those
  claims against the code, fix them, then set `docs_contract` to the date.
  `docs_contract` on a procedure no Markdown names, or on a declaration that
  is not a procedure, also fails. The association is by name: a claim that
  does not name the procedure, a `Name*` prefix and a change inside a helper
  the procedure calls are not seen; a procedure with no Updated date is left
  to `check_vba_jumps`.

Changing a supported entry in the manifest is the explicit compatibility
decision; record it in `CHANGELOG.md` in the same pull request. The gate reads
source text only: it does not compile VBA or prove that Excel resolves a
callback.

Known limit (#301): a declaration is looked up in the union of the modelled
environments, so a supported or callback symbol removed from only some of
them (for example a procedure wrapped whole in `#If Win64 Then`) still passes
when its signature is unchanged where it remains. Keep supported declarations
available in every environment, and review any `#If` around a whole public
procedure by hand.

## Markdown links and anchors

```sh
python tools/check_markdown_links.py --root .             # offline gate
python tools/check_markdown_links.py --root . --external  # network, weekly
```

The offline mode is a `check.py` gate. In every tracked `.md` file it resolves
relative links (inline, reference, `<a href>` and `<img src>`) against the
tracked tree, and checks each `#anchor` that points into a Markdown file.
Anchors are heading slugs and explicit `id`/`name` attributes. Slugs follow
GitHub's rule: lower-case, keep Unicode letters, marks, decimal digits,
connector punctuation, spaces and hyphens, then turn spaces into hyphens.
U+FE0F after an emoji is a mark, so it stays. Duplicate headings get `-1`,
`-2` suffixes. Links inside code and HTML comments are ignored, and anchors
into non-Markdown files (such as `#L10`) are not checked. Markdown backslash
escapes (`guide\(v2\).md`, `#dp\_start`) are decoded in Markdown link and
reference destinations and in headings, as GitHub does; HTML attributes and
autolinks are taken literally.

The `--external` mode checks each distinct http(s) URL once. 404, 410 and DNS
failures fail the run; blocked, rate-limited or unreachable URLs (403, 429,
5xx, timeouts) are warnings, because they do not prove a link is dead. The
**External Markdown links** workflow runs it weekly and on demand.

## Project-wide VBA call resolution (advisory)

```sh
python tools/check_vba_calls.py --root . --output test-results/check_vba_calls.json \
  --summary test-results/check_vba_calls.md
```

A diagnostic check, **not a release gate**: `check.py` does not run it, and the
static workflow runs it in a non-blocking step whose summary is added to the job
page. Its fixtures (`test_vba_calls.py`) do run inside `tool-tests`. It exists to
catch broken calls while the large modules are split (#24).

**What is analyzed.** `tools/vba-projects.json` declares each real VBA project
separately, never merged: `packaged-hosts` (the add-in and the demo workbook),
`core-harness` (production source and the ten `test/M_cDP_Test*.bas` modules, without `demo/`;
`tools/Certify-Excel.cmd -Configuration core-harness` runs it to prove the #35
boundary in Excel), `embedded-minimum` (production source alone, the smallest compilable import in
INSTALLATION.md), `embedded-with-demo` (production and demo source, without
the harness), `addin-without-demo` (production source with the add-in's
`ThisWorkbook` and Ribbon; `tools/Build-Addin.cmd -Configuration
addin-without-demo` builds it to prove the #86 boundary in Excel) and `starter`
(the starter workbook, `embedded-minimum` with its `ThisWorkbook` code). A configuration may list `optional_macro_targets`: names it lacks
on purpose because production runs them by name and reports their absence at
run time; only `VBA-CALL-030` is lifted for them. `embedded-minimum` lists the
two demo macros production runs by name (#86); `core-harness` adds the two
demo test macros the harness runs by name (#35). Every configuration is analyzed in each environment of
`check_vba_conditionals.py`, so alternative `#If` declarations are never
combined. A finding present in only some environments is reported as
`configuration_dependent` and never as a definite defect.

**What it checks**, for targets it can resolve with certainty:

| Code | Finding |
| --- | --- |
| `VBA-CALL-001` | unqualified call to a project-named procedure that no module declares |
| `VBA-CALL-002` | `Module.Member` or a typed class receiver naming an undeclared member |
| `VBA-CALL-003` | Private member used from another module |
| `VBA-CALL-004` | unqualified name public in two standard modules (VBA "Ambiguous name") |
| `VBA-CALL-005` | class name used as an object although its `VB_PredeclaredId` is `False` (no default instance) |
| `VBA-CALL-010`–`016` | too few/many arguments, omitted required, unknown, repeated or ParamArray named arguments, positional after named |
| `VBA-CALL-017` | property use needing an accessor (Get/Let/Set) that is not declared |
| `VBA-CALL-020` | conflicting declarations of one name in a module (Get/Let/Set of one property are one family, not a conflict) |
| `VBA-CALL-030` / `031` | literal `Application.Run`, `OnTime`, `OnKey`, `OnAction`, `CallByName`, `AddressOf`, macro-name or Ribbon target that is missing / only Private |
| `VBA-CALL-040` | advisory: same public name in more than one standard module |
| `VBA-CALL-090` / `091` | analysis failure / incomplete coverage |

Resolution follows VBA order: procedure locals and parameters, then the current
module, then public members of standard modules (`Option Private Module` keeps
them visible inside the project), then module names. An unresolved name is a
defect only when it matches `project_name_patterns` in the manifest, which match
case-insensitively, as VBA names do; anything else may be VBA, Excel, Office or
MSForms and is counted as unknown. A literal macro target qualified by a standard
module of the project (such as `"M_DP_Timer.M_Timer_Tick"`, with no workbook
prefix) is checked whatever its name; workbook-qualified and computed targets
stay unknown.

A procedure's use of its own name is a recursive call, and its arguments are
checked, when the procedure is a Sub, or when a Function or Property Get uses it
as a statement call, through `Call`, or with parentheses. Assigning to or reading
the bare name inside a Function is its return value, not a call. A parenthesised
use inside a parameterless Function is not checked, because it may index an array
result: the parser does not record whether a Function returns an array.

**Severities.** `error` is a definite defect in a gating configuration; `warning`
is advisory or comes from a non-gating configuration; `unknown` could not be
established; `failure` means the analysis itself is incomplete. The status is
`fail` with any error, `incomplete` when a module failed to parse, a conditional
is indeterminate or coverage is incomplete, and `pass` only otherwise. An empty
list is never a clean verdict after a failure: call checks are skipped for that
configuration and the status stays `incomplete`.

**Deliberately unsupported**, counted as unknown: argument type compatibility;
receivers typed `Object`, `Variant` or a library type; chains after a member
whose type is not a project class; UserForm controls and built-in members;
unused-procedure detection (callbacks and event handlers are classified as
external entry points instead); callback and event signatures; document modules,
which are not exported; and project `#Const` symbols.

When a module is added, renamed or moved, update `tools/vba-projects.json` in the
same change; an unlisted or missing module makes the report `incomplete`.

## Inspect the VBA inside a built package (diagnostic)

```sh
python tools/inspect_vba_package.py --package <file.xlam|file.xlsm> \
  --source . --source-rev <tag-or-sha> \
  --output test-results/package-inspection.json --summary test-results/package-inspection.md
```

Written for the automatic-startup investigation (#113); **not a release gate**
and not run by `check.py` or CI (its fixtures run in `tool-tests`). It reads the
package without opening Excel or running a macro, and reports:

- **Identity:** package filename, size and SHA-256, the `xl/vbaProject.bin` hash,
  the resolved source SHA and the tool version and revision.
- **Inventory:** every embedded module, including `ThisWorkbook` and worksheet
  modules, with its kind and raw SHA-256.
- **Startup wiring:** `Workbook_Open`, `Workbook_AddinInstall`, `Auto_Open` and a
  Ribbon `onLoad` callback: placement, signature, and whether each reaches
  `DP_Start` directly or through project procedures, per `#If` environment.
  Paths through `Application.Run`/`OnTime`/`CallByName` or undeclared project
  names are unknown, and earlier calls under `On Error GoTo` are listed.
  Calls in `If`/`ElseIf` conditions are traced before the branch body;
  `AddressOf` references remain unknown, not proof that the target executes.
- **Source comparison** with the `--configuration` modules of
  `tools/vba-projects.json` (default `packaged-hosts`) at `--source-rev`.

Extraction uses the standard library only: the zip container, then the VBA
storage of `vbaProject.bin` ([MS-CFB], [MS-OVBA] decompression). It fails closed:
any structural surprise is `VBA-PKG-090`, and the inspection is then `failed`,
never a clean result. This includes malformed Ribbon XML and prohibited DTDs;
the CLI still writes its JSON and readable reports. `--export-dir` accepts a folder of modules exported from the
VBE instead; that run is labelled `manual-export` (`VBA-PKG-092`) and stays
`incomplete`, because it does not prove what a package contains.

Comparison normalizes only: code page decoding, line endings, the export-only
header before `Attribute VB_Name`, trailing empty lines, and the `VB_Base`,
`VB_TemplateDerived` and `VB_Customizable` attributes that the VBE stores in
class and form streams but omits from exports. Raw hashes of both sides are kept.
A remaining difference is `VBA-PKG-012` unless it disappears once comments and
blank lines are removed (`VBA-PKG-015`).

The report keeps inspection completeness (`complete`, `incomplete`, `failed`)
separate from the findings outcome. `pass` needs a complete inspection and no
error. A hook that reaches `DP_Start` shows wiring, not that Excel calls it in a
given load mode: the compiled p-code, macro security, event state and add-in
load behaviour are not inspected. Only a fresh Excel session shows that.

| Code | Severity | Finding |
| --- | --- | --- |
| `VBA-PKG-001` | error | no correctly placed startup hook reaches `DP_Start` (unknown when a path is dynamic or analysis is incomplete) |
| `VBA-PKG-002` / `003` | error | lifecycle procedure misplaced / signature mismatch |
| `VBA-PKG-004` | warning | `DP_Start` reached only on a conditional path |
| `VBA-PKG-005` | unknown | dynamic or unresolved call on a startup path |
| `VBA-PKG-006` | info | hook text only in comments |
| `VBA-PKG-007` | warning | only `Workbook_AddinInstall` reaches `DP_Start` |
| `VBA-PKG-009` | info | an earlier call under `On Error GoTo` can skip `DP_Start` |
| `VBA-PKG-010` / `011` | error / warning | expected module missing / unexpected module |
| `VBA-PKG-012` / `015` | error / info | code differs / differs only in comments |
| `VBA-PKG-013` | info | document module with no tracked source |
| `VBA-PKG-014` | warning | module kind differs |
| `VBA-PKG-090` / `091` | failure | extraction failed / analysis incomplete |
| `VBA-PKG-092` | unknown | manual export, not package evidence |

## Run the regression pack in Excel (Windows)

`tools/Certify-Excel.cmd` (double click) or `tools/Certify-Excel.ps1` builds,
compiles and runs the regression pack of the checked-out commit in desktop
Excel, without manual imports. It needs Windows, desktop Excel, Git on the
`PATH`, and **Trust access to the VBA project object model** already turned on
(Excel → File → Options → Trust Center → Trust Center Settings → Macro
Settings). It reads the Trust Center settings and never changes them. Close
other Excel work first, and do not use Excel until the run ends.

```powershell
git switch <branch-or-sha>
git status                     # must show no changes to tracked files
.\tools\Certify-Excel.cmd      # or: powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Certify-Excel.ps1
```

The run:

1. reads the full SHA and refuses changes to tracked files (`-AllowDirty` runs
   anyway and records the run as not certification-grade);
2. starts its own visible Excel instance, adds a new workbook and imports the
   `packaged-hosts` modules of `tools/vba-projects.json` in their listed order
   (`-Configuration` picks another), checking that each keeps its name;
3. adds a generated `CertificationRunner` module, not part of the source, that
   calls the harness under an error handler, so a raised error is recorded
   instead of opening a modal **Run-time error** window;
4. compiles with **Debug → Compile VBAProject**; if the VBE does not show the
   result, it asks you to compile and answer Y or N;
5. saves the workbook, so that the `TwoProviders` suite can open copies of it,
   and runs `TST_DP_RunAll` (`-WithUISmoke` runs `TST_DP_RunAll_WithUISmoke`);
6. reads the summary, the suites dispatched and completed (`K9:K10`) and every
   row of `TST_DP_RESULTS`, saves the workbook again, closes Excel and opens the
   evidence folder.

The evidence folder, `DATETIMEPICKER-excel-<sha12>-<yyyyMMdd-HHmmss>` next to
the checkout (or `-BundleDir`), holds:

| File | Content |
| --- | --- |
| `certification.txt` | Verdict, commit, host and the harness summary line verbatim |
| `summary.json` | The same, machine-readable, with the reasons for a FAIL |
| `results.tsv` | Every row of `TST_DP_RESULTS` |
| `session.log` | Each step with its time |
| `DATETIMEPICKER-regression.xlsm` | The workbook as the run left it |

The exit code is 0 only when import and compile pass, the harness reports
`State=PASS` with no cleanup failure, every dispatched suite completed, Excel
accepts every close request (see [Closing Excel](#closing-excel)), and the
tree was clean. The run covers compilation and the regression pack; the manual
matrices of a release certification (RELEASING §6) are still separate.

## Run the regression pack inside a built package (Windows)

`-Package <file>` runs the regression pack inside a built `.xlam` add-in or demo
`.xlsm` instead of the source (RELEASING §7, step 10). Run it from the clean
checkout of the commit that built the package:

```powershell
.\tools\Certify-Excel.cmd -Package ..\DATETIMEPICKER-addin-<sha12>-<stamp>\DATETIMEPICKER.v1.3.0.xlam
```

It records the package's size and SHA-256, then runs two sessions, each in a
new Excel instance: `TST_DP_RunAll`, then `TST_DP_RunAll_WithUISmoke`. Each
session sets that instance's `Application.AutomationSecurity` to Low, so the
package's macros run without a **Security Notice**; the property is not saved
and the Trust Center settings stay as they are. If a policy refuses it, Excel
asks and the run waits for **Enable Macros**. Each session then opens the
package read-only (an add-in also gets a blank workbook,
which receives `TST_DP_RESULTS`), adds the generated runner to the open package
in memory, compiles, runs the pack, reads the results and closes everything
without saving. After each session it checks that the package's SHA-256 has not
changed. It also records the monitor count, the primary display's scaling, the
load mode, and how many other add-ins the instance has open; their names go to
`session.log` only, because they can identify the operator's environment. `-WithUISmoke` and `-Configuration` do not apply.

The evidence folder is `DATETIMEPICKER-package-<sha12>-<yyyyMMdd-HHmmss>`, with
`certification.txt`, `summary.json`, `session.log`, `results-standard.tsv` and
`results-ui_smoke.tsv`. The exit code is 0 only when, in both packs, the
compile passes, the harness reports `State=PASS` with no cleanup failure and
every dispatched suite completed; Excel accepts every close request; the tree
is clean; and the package hash never changes. The run proves what these bytes
did in Excel; the build evidence of `tools/Build-Addin.cmd` records which
commit built them.

## Draw the Ribbon icons

`tools/build_ribbon_icons.py` draws the five custom Ribbon images in
`src/ribbon/images/` from the shapes defined in the script
([#238](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/238),
[#247](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/247)). They follow the in-grid calendar icon,
`assets/DP_GridIcon_64.png`: white card, light grey border, blue `326EBA`
header band and blue glyphs, 64 × 64 RGBA.

| File | Button | Image |
|---|---|---|
| `dp_show_picker.png` | Show Picker | the in-grid calendar, pixel for pixel |
| `dp_reset.png` | Reset | the calendar with a circular-arrows badge |
| `dp_demo.png` | Demo | a presentation board with three people |
| `dp_today.png` | Insert Today | a tear-off calendar page with a large day number |
| `dp_now.png` | Insert Now | a stopwatch above a label that reads NOW |

Show Picker and the base of Reset are decoded from `assets/DP_GridIcon_64.png`,
so a change to the in-grid icon reaches them when the files are rewritten.

It needs only the Python standard library. To change an icon, edit its drawing
in the script, then rewrite the files and check them:

```sh
python tools/build_ribbon_icons.py
python tools/build_ribbon_icons.py --check
```

`--check` decodes each tracked PNG and compares it with the drawing pixel by
pixel; it does not compare file bytes, because zlib builds can compress the
same pixels differently. `tools/test_build_ribbon_icons.py` runs the same
comparison in the tool tests, so CI fails when a tracked icon and its drawing
disagree. Never edit the PNG files by hand.

## Build the add-in and check its Ribbon (Windows)

`tools/Build-Addin.cmd` (double click) or `tools/Build-Addin.ps1` builds the
add-in package of the checked-out commit with its Ribbon, reopens it in Excel
and checks it by automation (RELEASING §7). It asks nothing and does not wait
for a key, so it runs unattended
([#257](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/257)). It needs:
- Windows, desktop Excel, Git, and Python 3.11 or later on the `PATH`
  (`python`, or the `py` launcher);
- **Trust access to the VBA project object model** already turned on. The tool
  never changes it.

Close other Excel work first.

```powershell
git switch <branch-or-sha>
git status                     # must show no changes to tracked files
.\tools\Build-Addin.cmd        # or: powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Build-Addin.ps1
```

The run:

1. reads the full SHA and refuses changes to tracked files (`-AllowDirty`
   builds anyway and records the build as not release-grade);
2. runs `.github/scripts/check-ribbon-resources.py` on `src/ribbon`, so a
   missing Ribbon part or image stops the build;
3. imports the `packaged-hosts` modules of `tools/vba-projects.json` into a new
   workbook, as Certify-Excel does. The harness is included, as RELEASING §7
   requires for the add-in and the demo workbook;
4. writes the add-in's tracked `ThisWorkbook` code into the workbook's own
   `ThisWorkbook` module. The code lives in `src/addin/ThisWorkbook.cls`,
   listed under `document_modules` in `tools/vba-projects.json`, and the file's
   SHA-256 is recorded. A document module cannot be imported as a component, so
   the code after the export header is copied in. Its `Workbook_Open` hides the
   demo sheet and starts and preloads the picker; `Workbook_BeforeClose` stops
   it; and `Workbook_BeforePrint` closes the picker and purges grid icons;
5. compiles with **Debug → Compile VBAProject** and saves an `.xlam`. If the
   command is still enabled after ten seconds (a compile error, or a VBE that
   did not report the result), the build fails with that reason; nothing is
   asked;
6. injects `src/ribbon/` with `tools/build_ribbon_package.py`. That tool:
   - copies the parts into `customUI/` byte for byte;
   - adds the Office 2007 extensibility relationship to `_rels/.rels`, and a
     PNG content type when the package has none;
   - verifies the result before replacing the file;
   - refuses a package that already has a Ribbon;
7. removes the build machine's metadata with `tools/sanitize_package.py` (see
   [Remove build-machine metadata](#remove-build-machine-metadata-from-a-package)),
   then stamps the commit, version and UTC build time with
   `tools/stamp_package.py` (see
   [Stamp a package with its build](#stamp-a-package-with-its-build));
8. records the package size and SHA-256, and runs `tools/inspect_vba_package.py`
   on it. The inspection is advisory and its verdict does not decide the build;
9. opens the package read-only in a fresh Excel instance with a blank workbook,
   with that instance's `Application.AutomationSecurity` set to Low so that the
   package's macros run without a **Security Notice** (not saved; the Trust
   Center settings stay as they are), and checks it by automation:
   - every Ribbon callback named in the package's `customUI/customUI.xml` is
     a public procedure of the package's VBA project;
   - the package's macros run: `DP_Show`, the procedure behind Show Picker,
     runs;
   - the picker form is visible after `DP_Show` and unloaded after
     `DP_Close`, as `M_FormBridge_GetLoadedForm` and the form's `Visible`
     property report (the lookup never loads the form itself). Being loaded
     is not enough after `DP_Show`, because `Workbook_Open` may preload the
     form hidden. `Visible` is read through `IDispatch`, because PowerShell's
     COM adapter has no type information for a VBA UserForm and reads it as
     `$null`; a value that is not a Boolean is reported as `unreadable`;
10. closes without saving and checks that the package hash is unchanged.

Whether Excel renders the Ribbon icons cannot be read by automation. Step 2
and the injection verifier of step 6 check the image parts and relationships,
and the evidence says the rendering was not observed. `-RibbonCheck` asks the
operator, before the automated checks, the questions the build used to ask:

- Does Show Picker show its icon?
- Do Insert Today, Insert Now, Reset and Demo show theirs, with a separator
  after Insert Now?
- Does Show Picker open the picker?
- Do Insert Today and Insert Now write today's date and the current date and
  time into an empty cell?

`Build-Addin.cmd` and `Build-Demo.cmd` wait for a key at the end only with
`-RibbonCheck`.

The evidence folder, `DATETIMEPICKER-addin-<sha12>-<yyyyMMdd-HHmmss>` next to
the checkout (or `-BundleDir`), holds:

| File | Content |
| --- | --- |
| `build.txt` | Verdict, commit, host, build stamp, package hash, each automated package check and, with `-RibbonCheck`, the Ribbon answers |
| `summary.json` | The same, machine-readable, with the reasons for a FAIL; the checks are under `package_checks` |
| `DATETIMEPICKER-build-<sha12>.xlam` | The package (`-PackageName` sets another name) |
| `ribbon-injection.json` | Each injected part with its size and SHA-256, and the root relationship |
| `package-metadata.json` | The metadata found and removed, and the parts removed or edited |
| `package-stamp.json` | The build stamp added: source commit, version and UTC build time |
| `package-inspection.json`, `.md` | The advisory package inspection |
| `session.log` | Each step with its time |

The exit code is 0 only when every step and every automated package check
passes, every answer is yes (with `-RibbonCheck`), the hash is unchanged after
reopening, Excel accepts every close request (see
[Closing Excel](#closing-excel)), and the tree was clean. The tool does not run
the regression pack on the package; `tools/Certify-Excel.cmd -Package` does
(RELEASING §7 step 10).

### Build the demo workbook

`tools/Build-Demo.cmd` runs the same script with `-Demo`
([#222](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/222)). The
demo workbook has the same modules, the same `ThisWorkbook` code and the same
Ribbon as the add-in. The differences:

- after compiling, it calls `DP_Demo_PrepareReleaseWorkbook` in
  `demo/M_DP_DEMO.bas`, which builds the demo sheet and a **Start** sheet in
  front of it, activates Start and hides the demo sheet as `Workbook_Open`
  does. It returns `OK` or the error as text;
- it removes the new workbook's empty default sheets and stops if one is not
  empty. The workbook must end with a visible Start sheet and the very hidden
  demo sheet, in that order;
- it saves an `.xlsm` (`DATETIMEPICKER-demo-build-<sha12>.xlsm`, or
  `-PackageName`) into `DATETIMEPICKER-demo-<sha12>-<yyyyMMdd-HHmmss>`;
- after reopening it, with no blank workbook, it checks three more things by
  automation: the workbook opened on its Start sheet; the demo sheet can be
  shown by name; and its **Fill Table Column** button runs a public procedure
  of this package. `-RibbonCheck` adds two questions:
  - Does the workbook open on its Start sheet?
  - Does **Demo** show the demo sheet with a working **Fill Table Column**
    button?

The Start sheet says how to open the demo sheet and the picker, and names the
version and commit it was built from. `summary.json` records `"kind": "demo"`
and the sheets under `demo_content`; an add-in build records `"kind": "addin"`.

### Build the starter workbook

`tools/Build-Starter.cmd` runs the same script with `-Starter`
([#338](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/338)):

```powershell
.\tools\Build-Starter.cmd
```

The starter workbook is the clean base for a user's own workbook. The
differences from the add-in:

- it is built from the `starter` configuration: the production modules alone,
  with the `ThisWorkbook` code of `src/starter/ThisWorkbook.cls`, which is the
  start and stop code that README documents. There is no demo module, no test
  module and no Ribbon, because its **Demo** button would only report that the
  demo is not installed;
- after compiling, the script writes one sheet, **Start here**: a short note, a
  cell in date format to try the picker on, and links to the documentation. The
  other empty default sheets are removed, and a sheet that is not empty stops
  the build;
- it saves an `.xlsm` (`DATETIMEPICKER-starter-build-<sha12>.xlsm`, or
  `-PackageName`) into `DATETIMEPICKER-starter-<sha12>-<yyyyMMdd-HHmmss>`;
- it is reopened beside an empty workbook, and the package checks are:

| Check | What it proves |
| --- | --- |
| `starts_on_open` | Opening the workbook, and nothing else, put it on the list of running copies |
| `opens_on_start` | The workbook opened on its **Start here** sheet |
| `macros_run`, `picker_opens`, `picker_closes` | `DP_Show` shows the form and `DP_Close` unloads it |
| `stops_on_close` | After the workbook closed in a running Excel, the list of running copies is empty, and the empty workbook has no right-click entry and no grid icon |

The list of running copies belongs to the Excel process and only VBA can read
it, so the script opens the same file once more with events off and asks it.
Automation cannot read whether `Ctrl + Shift + D` is free again.
`-RibbonCheck` is refused, because there is no Ribbon to look at. The starter has
no regression harness, so `Certify-Excel.cmd -Package` cannot run on it: these
checks are its release evidence, and the same source runs both packs in the
other two packages.

## Closing Excel

Both tools close the Excel instances they start through
`tools/ExcelCleanup.psm1`. It closes each workbook without saving, asks Excel
to quit and releases each COM reference. Every step is tried even when an
earlier one fails, and an error that stopped the run earlier is kept.

Each failed step is:
- written to `session.log`;
- recorded under `cleanup` in `summary.json`, with status `FAIL`;
- listed among the reasons, so the verdict is FAIL and the exit code 1;
- shown as `Excel cleanup: FAIL` in `certification.txt` or `build.txt`.

`Excel cleanup: PASS` means that Excel accepted every request. It does not
prove that the `EXCEL.EXE` process has ended: Windows ends it once every
reference is released, which the tools cannot observe. If Excel is still
running after a run, close it in Task Manager before the next run.

`tools/Test-ExcelCleanup.ps1` checks this behaviour without Excel. It uses
stand-in objects whose `Close` and `Quit` succeed or throw, and checks that
every step is tried and that a failure cannot give PASS:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Test-ExcelCleanup.ps1
```

It prints one line per case and exits 0 only when every case passes.
`tools/test_excel_cleanup.py`, run by `tools/check.py`, checks that both tools
close Excel only through the module and record its result before the verdict.
The one other `Close` is the action that the starter's `stops_on_close` check
tests; that check fails when the call fails.

## Remove build-machine metadata from a package

When Excel saves a workbook or add-in, it records details of the machine and
account that saved it. Every package published up to v1.2.2 carried them
([#221](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/221)).
`tools/sanitize_package.py` finds and removes:

| Where | What |
| --- | --- |
| `x15ac:absPath` in `xl/workbook.xml` | The folder the file was saved from |
| `docMetadata/` | A Microsoft Purview sensitivity label, with the tenant ID |
| `customXml/` | Document-library content-type metadata |
| `xl/printerSettings/` | The printer's settings, including its name |
| `dc:creator`, `cp:lastModifiedBy` in `docProps/core.xml` | The author and last editor |
| `Company`, `Manager` in `docProps/app.xml` | The organization and manager |

```sh
python tools/sanitize_package.py --check <package>...          # report; exit 1 if any is found
python tools/sanitize_package.py <package> --output <copy>      # write a sanitized copy
python tools/sanitize_package.py <package> --in-place           # replace the package
```

How it changes the package:
- It drops those parts together with their relationships, content types and
  `r:id` references, and removes the elements and values.
- Every other part keeps identical content, in the same order. That includes
  `xl/vbaProject.bin`, the cell data and the Ribbon parts.
- Elements and attributes are recognised by namespace and local name, so a part
  that binds another prefix (or none) is handled the same way.

Before replacing anything, it checks the result:
- the copy reads back;
- no metadata remains;
- the untouched parts are byte-identical;
- no relationship points to a missing part.

`--report <file>` writes the findings and the parts removed or edited as JSON.
`tools/Build-Addin.cmd` runs it before reopening and hashing the add-in, and
`check_release.py` refuses a package that still carries any of it.

## Stamp a package with its build

`tools/stamp_package.py` adds `docProps/custom.xml` to a built package, with
three custom document properties
([#16](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/16)):

| Property | Value |
| --- | --- |
| `DateTimePicker.SourceCommit` | The full commit the package was built from |
| `DateTimePicker.Version` | `VERSION` at that commit |
| `DateTimePicker.BuildTime` | The build time, UTC, `YYYY-MM-DDTHH:MM:SSZ` |

```sh
python tools/stamp_package.py --package <package> --commit <full-sha> --version <x.y.z> [--report <file.json>]
```

Excel shows them under **File > Info > Properties > Advanced Properties >
Custom**. The stamp is a diagnostic convenience: it tells which build a file
came from, while the [release manifest](../RELEASING.md#release-manifest)'s
SHA-256 binds the published bytes. The tool refuses a package that already has
custom document properties (a fresh build has none), copies every other part
unchanged, and checks that the stamp reads back before it replaces the file.
`tools/Build-Addin.ps1` runs it after `sanitize_package.py`, before the package
is hashed and reopened, and records it as `stamp` in `summary.json`;
`tools/assemble_release.py` refuses a build whose stamp did not pass, and
`check_release.py` refuses a v1.3.0 or later package whose stamp does not name
the release commit and version. `tools/test_stamp_package.py` holds the
fixtures.

## Render the user manual to PDF

`tools/render_manual.py` turns `docs/USER_MANUAL.md` into one self-contained
HTML file and, through headless Chrome, Edge or Chromium, into the PDF that each
release publishes (RELEASING §7). It needs Python-Markdown and pypdf, from their
own hash-locked lock file:

```sh
python -m pip install --require-hashes --only-binary=:all: -r tools/requirements-docs.txt
python tools/render_manual.py --html test-results/USER_MANUAL.html --pdf test-results/USER_MANUAL.pdf
```

The **User manual PDF** workflow (`.github/workflows/user-manual.yml`) runs the
same command on Ubuntu with Chrome for every push to `main` and the release
branches and every pull request. It renders the pushed commit, or the pull
request's head commit, and keeps the PDF, the HTML and a `COMMIT` file as the
artifact `user-manual-<sha>` for 90 days. The released PDF is that artifact
(see [Run the whole release](#run-the-whole-release-windows)): a managed Chrome
or Edge that refuses DevTools cannot print headless.

The HTML:
- embeds every image as a data URI, and accepts only images inside the
  repository;
- turns GitHub alerts (`> [!NOTE]` and the like) into styled boxes;
- points links to other repository files at GitHub at one revision. That is the
  checked-out commit, or `--ref`, so the PDF never links to a moving branch;
- replaces the manual's Contents list with a table of contents of its sections.

The PDF has:
- page numbers ("Page X of Y");
- a running title;
- bookmarks (the document outline);
- the page of each section in the table of contents.

To get those pages, the PDF is printed twice:
1. pypdf reads each section's page from the first print's outline;
2. the second print fills the pages into the contents, and must keep every
   section on the same page.

The browser must support `--generate-pdf-document-outline`, as current Chrome
and Edge do; the script stops if the PDF has no outline.

The browser is found on the `PATH` or in its usual Windows folder; `--browser`
names it explicitly. The script stops if the browser writes no PDF. The PDF's
bytes include its creation time, so a release hashes the file it publishes.

`tool-tests` covers the alert, image, link, contents, page-matching and browser
handling without Python-Markdown or pypdf. It renders the real manual too when
Python-Markdown is installed.

To change the Markdown version, edit `tools/requirements-docs.in` and
regenerate the lock with pip-tools from `tools/`, on the CI Python version:

```sh
pip-compile --allow-unsafe --generate-hashes --no-emit-index-url --output-file=requirements-docs.txt --strip-extras requirements-docs.in
```

## Traffic history (repository analytics)

`tools/traffic_export.py` is used only by the **Daily traffic export** workflow.
`build` merges saved traffic API responses (`views.json`, `clones.json`,
`referrers.json`, `paths.json`, `repo.json`) into the CSV history and badge
files of the `traffic-history` branch; `alert` opens one issue per day on a
traffic spike, a new star or fork, or a new referrer. It never calls the
traffic API and never receives the App key or token; see SECURITY.md,
"Repository automation credentials". Its fixtures run in `tool-tests`.

## Scheduled workflow health

A scheduled workflow can stop running without any failed run to show for it,
and it cannot notice that itself (#15). The **Scheduled workflow health**
workflow (`.github/workflows/workflow-health.yml`) runs
`tools/workflow_health.py` daily and again each time a monitored workflow
completes on `main`, so its own schedule is checked by runs it does not
start. For every workflow with an `on.schedule`:

| Item | Rule |
|---|---|
| Cadence | From the cron: `minute hour * * *` is daily (24 h), `minute hour * * weekday` weekly (168 h); `check_source` rejects any other form |
| Freshness threshold | Twice the cadence plus 6 h (54 h daily, 342 h weekly), so one dropped run is tolerated |
| Unhealthy | The workflow is not `active`; its latest completed scheduled run ended `failure`, `timed_out`, `startup_failure` or `action_required`; or no scheduled run succeeded within the threshold (none ever, once the workflow is older than the threshold) |

While anything is unhealthy one issue titled *Scheduled workflow health alert*
stays open. It is opened on the first problem, names the failed job and step
of a failed run (a failed *Mint a short-lived traffic token* step points at the
traffic App key; see SECURITY.md), gets a new description and a comment when
the set of problems changes, and is closed with a comment on recovery. A
cancelled run is not a failure; the threshold covers it. The health run
succeeds once the issue is up to date and fails only when it cannot read the
Actions API or write the issue, which the next health run then reports.

`check_source` keeps the arrangement complete: every scheduled workflow needs
a name and one daily or weekly cron, names are unique, and
`workflow-health.yml` must be scheduled and list every other scheduled
workflow under `on.workflow_run.workflows`, with `types: [completed]` and
`branches: [main]`. A workflow added with a schedule is therefore monitored or
the gate fails. Not covered: GitHub disabling every scheduled workflow at
once after 60 days without repository activity, because no run is then left
to report it.

To check without touching the issue:

```sh
python tools/workflow_health.py --repo danielep71/VBA-DATETIMEPICKER --no-issue
```

`ScheduledHealthTests` (in `test_tooling.py`) and `test_workflow_health.py`
hold the fixtures.

## Prepare and check one release record

After building the packages from the exact candidate, prepare one record:

```sh
python tools/check_release.py --prepare --candidate-sha <full-sha> \
  --assets-dir release-assets --output test-results/release-evidence.json
```

The command captures package names, sizes and hashes. Every Excel result starts
as `NOT RUN`; it never infers a pass. Existing evidence is never overwritten by
preparation. Fill this JSON with each package's compile result and environment,
the standard and UI-smoke results of the add-in and the demo workbook, the
starter workbook's `package_checks` (from v1.4.0), and the six manual matrix
records. Set expected
test/suite totals from the frozen candidate's harness, not from a previous
release or the observed count alone. Record subcase coverage in `detail`; a
partially exercised matrix remains `NOT RUN`, with the passed subset described.

Environment fields are strings: Excel/Windows versions, bitness, scaling,
monitor count, load mode and other loaded add-ins. The expected package names
are `DATETIMEPICKER.vX.Y.Z.xlam` and `DATETIMEPICKER-demo-vX.Y.Z.xlsm`.

On a clean checkout of the candidate, run the static command in CI mode and:

```sh
git fetch origin main --tags
python tools/check.py --ci
python tools/check_release.py --evidence test-results/release-evidence.json \
  --assets-dir release-assets --static-report test-results/static-checks.json
```

From v1.3.0 validation also needs `--manifest release-assets/release-manifest.json`
([format](../RELEASING.md#release-manifest)). The validator recomputes the
manifest from Git at the candidate, the record, the PDF and the exact
`--evidence` bytes, refuses any difference, and requires the `customUI/` parts
of the add-in and the demo workbook to be the `src/ribbon/` inputs byte for byte and their
[build stamp](#stamp-a-package-with-its-build) to name the candidate and its
version. For a record
filled by hand, `--write-manifest <new file>` with `--evidence` and
`--assets-dir` writes it; it never overwrites a file.

After tagging, add `--require-tag` to verify the annotated tag and its target.
After publication, the **Verify published release evidence** manual workflow
accepts the candidate SHA and completed JSON, downloads the two published
packages, the PDF, `release-evidence.json` and, when the release has one,
`release-manifest.json`, and validates their hashes. It runs on its own when a
release is published. It uses trusted `main` tooling and reads
the successful exact-candidate static workflow artifact (30-day retention),
without executing candidate code. It makes no repository changes. If that
artifact has expired, use the local commands with retained evidence; the hosted
workflow fails rather than substituting another commit's report.

The validator requires the candidate to be reachable from fetched `origin/main`
and records the main SHA used for that check. It rejects stale candidate IDs, missing hosts, failed compile,
incomplete/failed regressions, cleanup failures, changed bytes, packages that
still carry build-machine metadata, and unaccepted manual gaps. `NOT RUN` needs a named `accepted_by` and a description; output is
`pass_with_limitations`, with the gaps retained individually. A reported `FAIL`
blocks validation. Acceptance remains a maintainer decision, not an automatic
waiver. Successful validation checks record consistency; it does not authenticate
the author, prove that the files were built from the claimed source, or verify
that a described manual test happened. Keep the original logs with the record.

Use this for future candidates containing these tools. Do not reconstruct or
re-certify v1.2.2: its accepted limitations, tag and packages remain authoritative.

### Assemble the record from the evidence folders

`tools/assemble_release.py` fills the record from recorded output instead of by
hand ([#222](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/222)). It
reads:

- two source runs of `tools/Certify-Excel.cmd`, standard and `-WithUISmoke`;
- for the add-in and the demo workbook, the build folder
  (`tools/Build-Addin.cmd`, `tools/Build-Demo.cmd`; each writes `"kind"`) and the
  `Certify-Excel.cmd -Package` run;
- from v1.4.0, the build folder of the starter workbook
  (`tools/Build-Starter.cmd`), whose package checks are its evidence;
- `release-assets/` with the packages and the user manual PDF;
- the exact-candidate `static-checks.json`;
- `manual-checks.json`, the six manual records (from `Release.cmd`: NOT RUN,
  accepted by the Git `user.name`)
  (the same objects as the `manual` member of the record).

```sh
python tools/assemble_release.py --candidate-sha <full-sha> \
  --assets-dir release-assets --static-report test-results/static-checks.json \
  --source-standard <folder> --source-ui-smoke <folder> \
  --addin-build <folder> --addin-run <folder> --demo-build <folder> --demo-run <folder> \
  --starter-build <folder> \
  --manual manual-checks.json --title "<short title>" --refs 88 89 \
  --evidence-issue 122 --output-dir release-out
```

It refuses the input unless every folder names the candidate SHA, a clean tree
and PASS; each package's SHA-256 is the same in its build, its package run and
`release-assets/`, and never changed during a run; every dispatched suite
completed and the suites dispatched equal the `TST_DP_RegisterSuite` lines of
`TST_DP_SuiteRegistry` in the candidate's `test/M_cDP_TestSupport.bas` (all of
them with UI smoke, all but `UISmoke` without); and Excel, Windows and bitness are known. Each pack's
expected total is the source run's total for the same commit, so a package that
runs fewer assertions than its source fails. The record is then validated with
`check_release.py`.

It also refuses a build of any configuration but `packaged-hosts`, or `starter`
for the starter workbook. It writes
five files into a new or empty `--output-dir` and never overwrites one:

| File | Content |
| --- | --- |
| `release-evidence.json` | The record, with the PDF under `documents` |
| `release-manifest.json` | The [release manifest](../RELEASING.md#release-manifest) (#16): the SHA-256 of every build and test input at the candidate, of the published files and of `release-evidence.json` as written |
| `release-check.json` | `check_release.py`'s result: `pass` or `pass_with_limitations` |
| `tag-message.txt` | The annotated tag's message in the RELEASING §9 template |
| `release-notes.md` | The candidate's dated CHANGELOG section with links resolved at the tag, the downloads with SHA-256 (the manifest's included), the results of both packs on the add-in and the demo workbook, the starter workbook's checks, the environment, the manual checks and the deviations |

A manual check `NOT RUN` with a named `accepted_by` becomes a deviation in the
tag message and the notes. The tool tags nothing and publishes nothing.

## Run the whole release (Windows)

`tools/Release.cmd` (or `tools/Release.ps1`) runs RELEASING sections 5 to 11
from one command, on a clean checkout of the exact `origin/main` commit
([RELEASING](../RELEASING.md#one-command),
[#222](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/222)). It needs
everything the other Windows tools need, plus GitHub CLI (`gh`, signed in).
It needs neither Node.js nor a browser that can print headless: it downloads,
for the same commit, the `static-checks.json` that CI wrote on the push run of
`main`, and the PDF that the **User manual PDF** workflow rendered. A managed
Chrome or Edge that refuses DevTools ("DevTools remote debugging is disallowed
by the system admin") cannot print the manual locally.

```powershell
.\tools\Release.cmd -DryRun -Title "<short title>" -Refs 88,89 -EvidenceIssue 122
```

`-Title` and `-EvidenceIssue` are asked for when missing; `-Refs` takes issue
numbers separated by commas. Each step runs the existing tool in its own
PowerShell process in the same console, and its exit code decides. Nothing is
asked but the tag: the builds ask nothing and run their automated package
checks, the PDF is checked
against the commit, and the six manual checks are recorded as NOT RUN,
accepted by the Git `user.name`. Excel ending by itself while a run closes is
logged, not counted as a cleanup failure, when the call reports that Excel has
already exited. The release folder,
`DATETIMEPICKER-release-vX.Y.Z-<sha12>-<yyyyMMdd-HHmmss>` next to the checkout,
holds:

| Path | Content |
| --- | --- |
| `static/` | The CI static report of the commit (`static-checks.json` and its logs), and `ribbon-resources.txt` |
| `source-standard/`, `source-ui_smoke/` | The two source runs of `Certify-Excel.ps1` |
| `addin-build/`, `demo-build/`, `starter-build/` | The builds, with the release file names |
| `addin-run/`, `demo-run/` | The package runs of `Certify-Excel.ps1 -Package` |
| `manual/`, `manual-checks.json` | The PDF as downloaded from CI with the commit it was rendered from, and the six manual records |
| `release-assets/` | The three packages, the PDF, `release-evidence.json` and `release-manifest.json`, as published |
| `evidence/` | The output of `tools/assemble_release.py` |
| `assets-check-<stamp>.json` | The check of `release-assets/` against the evidence before the confirmation |
| `published/`, `published-check.json` | The release downloaded again, and its validation with the tag |
| `release.txt`, `release.json`, `session.log` | Each step with its result, and the reason it stopped |

The preflight refuses a commit that is not `origin/main`, a tree that is not
clean, a `VERSION` without a dated CHANGELOG section, an existing tag or
release, and a commit without a successful static-checks push run on `main`.
`-DryRun` stops after the final confirmation step, before anything is tagged or
published. `-Rehearse` tries the command on any clean checkout, such as a pull
request branch: it skips the release-state checks (main, `VERSION`,
CHANGELOG, tag, release, static run), takes the PDF of any successful run for
the commit (the pull request's, for a branch), runs steps 2 to 7 and stops
before the evidence, so its result is never release evidence.

`-Resume <release folder>` continues a run that stopped, in the same folder:

```powershell
.\tools\Release.cmd -Resume ..\DATETIMEPICKER-release-v1.3.0-<sha12>-<stamp>
```

The title, references and certification issue are taken from that run. The
preflight runs again. The steps from 2 that passed, in a row, are kept, and
the run continues from the first one that did not. A step that runs again
first moves its earlier folders aside as `<name>.failed-<yyyyMMdd-HHmmss>`,
because the tools never write into a folder that is not empty. A release
resumes only at the same commit; a rehearsal may keep steps that ran at an
earlier commit of the tools, and `release.txt` says so. Whether step 8 was
kept or not, the final confirmation step first checks the packages, the PDF,
`release-evidence.json` and `release-manifest.json` in `release-assets/`
against the evidence again
(`assets-check-<stamp>.json`), so files changed after an earlier run are never
published.

Without `-DryRun`, you type the tag to confirm. The command then checks that
`origin/main` has not moved and pushes the annotated tag. It creates the
release, downloads it again and compares every file with the tested one, then
runs `check_release.py --require-tag`. If the release cannot be created after
the tag was pushed, it says so and leaves the tag: RELEASING's
[Recovery](../RELEASING.md#-recovery) applies.

## Template origin and adaptations

Adopted from `danielep71/EXCEL-VBA-PROJECT-TEMPLATE` at
`b903fe44ef6a032c4689870b83745afa1c22490d` under MIT (Daniele Penza):

- `_gatelib.py`: docstrings no longer refer to template-only tools;
  `capture_output=True` replaces the equivalent explicit pipes.
- `check_committed_whitespace.py`: also enforces the line-ending policy of
  `.gitattributes` (#15). Every text file is stored normalized, with no CRLF in
  the blob; `.bas`, `.cls`, `.frm` and `.md` must be text files (not `binary` or `-text`) that check out as CRLF and LF respectively;
  working-tree mode also rejects files on disk whose line endings differ from
  their `eol` attribute. The self-test has a fixture for each defect.
- `check_vba_conditionals.py`: Windows environments explicitly set `Mac=False`;
  the unknown-symbol fixture uses a genuinely unknown project symbol.
- `check_vba_jumps.py`: evaluates each reachable conditional source separately,
  retaining original line numbers for alternative procedure declarations. It
  also checks procedure structure (#15): every `Sub`, `Function` or `Property`
  is closed by the `End` of the same kind before the next opener, and every
  `Exit Sub` / `Exit Function` / `Exit Property` matches its procedure. `Rem`
  comments are ignored at line start, after a colon and after a numeric label.
  It also checks the documentation headers (#15): the component header after
  the `Attribute` and `Option` lines (`MODULE:` for standard modules, forms and
  document modules, `CLASS:` for class modules, naming the `VB_Name`), and the
  header after each procedure signature (lone apostrophe, banner, centered
  UPPERCASE title, banner). Both need the fields from PURPOSE to NOTES in
  order, each non-empty and indented three spaces. A component header then
  ends with UPDATED and one valid `YYYY-MM-DD` date, and may add fields between
  NOTES and UPDATED. A procedure header ends instead with a lone apostrophe
  line, `' Author: <name>` and `' Updated: YYYY-MM-DD` (one valid date), right
  before its closing banner; the former UPDATED field fails there (#305).
  Every banner line must be 80 columns. A signature split by `#If VBA7` is
  checked once, at the header after its active alternative.
  With `--base` (`tools/check.py` passes the pull request's base revision in
  CI), it also reports a stale Updated date (#15): a procedure whose code
  changed since the merge base must carry a later Updated date than it had
  there; a base from before #305 is read from its UPDATED field. Code is compared without comments, blank lines, indentation, line
  continuations or identifier case, and with the house-style reformat undone
  (renamed locals declared with `Dim`, `Static` or `Const` in the procedure, so a
  `ReDim` of a module-level array keeps its name; `VBA.` qualifiers, `$` string functions, a named `Next`
  counter, an explicit default `ByRef`, `vbNullString` for `""`, split `:`
  statements (except in a single-line `If`, whose colon statements stay
  conditional), a `Set local = Nothing` with no later use and no loop closing
  after it, an empty `Case Else`, and an `Exit` just before the procedure's
  `End`),
  so a pure restyle keeps its date as the house style requires. Any other
  change, string literals included, needs a new date. Each definition of a
  procedure given in several `#If` branches is compared. New, removed and moved
  procedures are not compared, and the component header's own UPDATED date is
  not checked. Without `--base` (local runs and pushes) the stale check is
  skipped; an unresolvable base fails the gate. Known limits, not reported:
  swapping the bodies of two full `#If` definitions of a procedure; a final
  `Set x = Nothing` on a `Static` local, which is read as cleanup (#297);
  locals renamed in sequence, which can collide when a procedure declares a
  local named like the canonical names (`v0`, `v1`, ...), so that swapping
  two such locals keeps the fingerprint; and a named-argument label
  (`Name:=`) that matches a local, which is renamed with it, so changing
  which parameter a call supplies can keep the fingerprint (#301). Give
  such a change a new Updated date by hand.
- CodeQL workflow: adds the `actions` language and a timeout on the eligibility
  job (#151). Dependabot keeps the action pins current, so they can be newer
  than the template's; the actionlint pin matches it. CodeQL action paths are
  grouped in Dependabot.

All adopted tools carry the type annotations and line wrapping that the Ruff
and mypy gates require; their behaviour is unchanged.

`check.py`, `check_source.py`, `check_release.py`, their tests and the static/release
workflows are DateTimePicker-specific adapters. They preserve `src/`, `demo/`
and `test/`; no initializer is run and no full template-contract adoption is claimed.

`check_source.py` also keeps the split regression harness to its contract
(#61): every `test/` module other than the runner `M_cDP_Test` is
`Option Private Module`; the only argument-free Public Subs, which Excel lists
in the macro dialog (Alt+F8), are the runner's `TST_DP_RunAll`,
`TST_DP_RunAll_WithUISmoke` and `TST_DP_ReportEnvironment`, and
`demo/test/M_DEMO_TEST.bas` has none; and every suite registered in
`TST_DP_SuiteRegistry` has a `TST_DP_RunSuiteSafe` case, and every case a
registration.

It also rejects UserForm resource defects (a `.frm` without a `.frx`
reference, an untracked or out-of-folder `.frx`, an offset outside the file)
and, for #15, any workflow job other than `traffic` in `daily-traffic.yml`
that requests the `analytics` environment. The reader accepts only
`environment: <name>` or a block mapping with `name: <name>`, where the name
is plain or simply quoted and uses letters, digits, `_`, `.` and `-`; quoted
keys and `\x`, `\u`, `\U` escapes are decoded first. Everything else fails
closed: an expression, a flow mapping, a sequence, block scalar, tag, anchor,
alias or merge key, a value continued on the next line or with an unterminated
quote, an inline `jobs:` mapping, a flow-style job, indented top-level keys,
and any line at the top level, on a job line or among a job's keys that is not
a plain `key:` line or a sequence item (explicit `? key` / `: value` keys). Block-scalar contents (`run: |` scripts) and quoted scalars are not read
as anchors or aliases. A backstop then rejects any other non-comment mention of
`analytics` in a workflow. The check is a text-level guard, not a YAML parser;
the environment's protection rules remain the access control.
`FormResourceTests` and `AnalyticsEnvironmentTests` hold the negative fixtures.

For the #15 workflow failure policy, `check_source.py` reads each workflow's
plain block YAML (mappings, sequences, block and continued scalars, quoted
keys) and rejects any step that can hide a failure:

- a job with `continue-on-error`, or a step with it unless its name contains
  `(advisory` or a later step of the same job reads `steps.<id>.outcome`
  (`.conclusion` does not count: `continue-on-error` turns it into success);
- a run script that turns off `errexit` or `pipefail` (`set +e`,
  `set +o pipefail`), discards a failure with `|| true`, `|| :`, `|| exit 0`
  or `|| echo` / `|| printf` without an `exit`, or captures `$?` in a variable
  it never reads; `|| true` after `head`, `tail`, `cat`, `echo` or `printf` is
  diagnostic output and is allowed only when every command it rescues is one
  of these. A `{ ... }` or `( ... )` fallback is read as a whole, even over
  several lines, and a line that ends with `||`, `&&` or `|` is read together
  with the next line, as bash runs it. Comments are stripped with quote
  awareness, so a `#` inside a quoted string does not hide the rest of a line,
  and the literal text of a quoted string is not read as shell syntax; the
  `$( ... )` and backtick substitutions inside it are, because they run;
- a pipe in a script not run by `shell: bash` (step, job or workflow
  default) before `set -o pipefail` is in force, because only `shell: bash`
  runs with `pipefail`. Only an unconditional top-level `set -o pipefail`
  counts: at the start of a list, outside any `if`, loop, `case`, `{ }` or
  `( )`, and not part of a pipeline; any other form counts as absent;
- a shell other than `bash` and `sh`, the Windows default shell, a `steps`
  value or a step that is not a block, and any line that is not a plain
  `key:` line or a sequence item.

The check is text-level, not a shell parser: it does not prove that an
`outcome` check really fails the job, and shell forms it does not model
(`trap`, `eval`, functions, a `case` pattern with `|`, here-documents) are
read as plain text. Workflows should keep their run scripts to the forms
above. `WorkflowFailurePolicyTests` holds the negative fixtures.

Known limits of the reader (#301), which are not reported:

- the YAML reader strips ` #` comments without regard to quotes, so an inline
  quoted `run:` value with ` #` inside a nested string (`run: 'echo " # x";
  false || true'`) is cut there before the shell checks read it: write such
  scripts as block scalars (`run: |`);
- quoted literal text is blanked, so `|| exit "0"` reads as `|| exit ""` and
  is accepted: write exit statuses unquoted;
- a fallback that contains a bare `exit` is accepted even when an earlier
  command in it has replaced `$?` (`false || { echo failed; exit; }` exits
  with success): always give the fallback's `exit` an explicit non-zero
  status.

For the #15 rule that secret material never reaches diagnostic output,
`check_source.py` also reads every run script. GitHub masks registered
secrets and tokens in logs, but not values derived from them, and a shell
trace prints every expanded word. A workflow fails the gate when:

- a run script expands `${{ secrets.* }}`, `${{ github.token }}` or
  `${{ steps.<id>.outputs.token }}` itself instead of reading an `env`
  variable;
- a script turns on tracing (`set -x`, `set -o xtrace`, `bash -x`, also after
  other options such as `bash -e -x`), a step's
  `shell` or a workflow- or job-level `defaults.run.shell` does, or the
  workflow sets `ACTIONS_STEP_DEBUG` / `ACTIONS_RUNNER_DEBUG`. Text inside a
  quoted string is not a command, so `echo "Do not enable set -x"` passes;
- in a step whose effective `env` (workflow, job and step levels merged, the
  step winning) holds a credential, the
  script `echo`es or `printf`s that variable to the log, dumps the environment
  (`env`, `printenv`, `export -p`, a bare `set`), or derives a value from it
  with `base64` without masking that value. The derived value must be
  assigned on its own line (`NAME=$( ... | base64 )`), and the first later
  line that expands `$NAME` must be `echo "::add-mask::$NAME"`, written to
  stdout with no redirection; masking the original credential does not mask
  its encoding. A print piped into another command, captured by `$( )` or
  backticks, or redirected to a file is not a log write (a plain `( )`
  subshell still writes to the log), and `echo "::add-mask::..."` is
  allowed; a print sent to stderr (`>&2`, `/dev/stderr`) still reaches the
  log.

The audit found the two `AUTHORIZATION: basic` headers of
`daily-traffic.yml`, which encoded `GITHUB_TOKEN` in base64 without masking
the result; both are now masked. The check reads text, and it has known
limits:

- it does not follow a credential copied into another variable;
- it reads each script line on its own, so a `$( )` capture split over several
  lines is reported as a print: keep a capture on one line;
- it accepts a mask line that expands the derived variable with a parameter
  transformation, such as `${NAME:0:8}`, which masks only that fragment:
  always mask the whole `$NAME`;
- it accepts the mask anywhere on the first line that uses the derived value,
  so `echo "$NAME" && echo "::add-mask::$NAME"` passes: put the mask on its
  own line before any other use;
- it ends a print's arguments at a `;`, `|`, `&` or `)` even inside a
  double-quoted string, so `echo "token; ${TOKEN:0:8}"` is not reported: never
  print any part of a credential;
- it treats `printenv` with arguments as a selection, not a dump, and the
  `base64` rule looks for a `$NAME` expansion, so `printenv TOKEN | base64`
  is not reported (#301): never pass a credential's name to `printenv`.

The Python and Node tools are covered by review (none of them prints a
token). `SecretOutputTests` holds the negative fixtures.

The canonical template's provisioning, portfolio, generated-project pilots and
Wiki publication machinery are not applicable to this existing repository.
