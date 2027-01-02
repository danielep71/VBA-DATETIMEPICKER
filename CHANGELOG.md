<div align="center">

# 📜 Changelog

### Release history for the source-first Excel Date / Time Picker

[![Format](https://img.shields.io/badge/Format-Keep_a_Changelog-0969da?style=flat-square)](https://keepachangelog.com/en/1.1.0/)
[![Versioning](https://img.shields.io/badge/Versioning-SemVer-6f42c1?style=flat-square)](https://semver.org/spec/v2.0.0.html)
[![Dates](https://img.shields.io/badge/Dates-YYYY--MM--DD-217346?style=flat-square)](#date-and-version-rules)
[![Staging](https://img.shields.io/badge/Staging-Unreleased_first-d97706?style=flat-square)](#unreleased)
[![Contributing](https://img.shields.io/badge/Changes-Contribution_guide-2ea44f?style=flat-square)](CONTRIBUTING.md)

<br>

**User-visible history · Explicit compatibility · Reproducible evidence · Immutable releases**

</div>

---

All notable changes to **VBA Date / Time Picker** are documented here.

This changelog follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/)
and [Semantic Versioning](https://semver.org/spec/v2.0.0.html). It records
released behavior and material unreleased changes; it is not a commit log, issue
tracker, or substitute for release evidence.

Versioning covers the documented consumer API and its behavioral contracts: names and signatures, enums and result types, defaults, write-back and formula semantics, settings persistence, runtime ownership, and stable integration identifiers. Members exposed only for Excel, RibbonX, callbacks, timers, shapes, or tests are not automatically supported API.

---

## 🧭 Maintenance policy

- Add material changes under **Unreleased** in the same pull request as the
  behavior or documentation they describe.
- Write from the user's perspective: describe the observable result, contract,
  compatibility impact, and migration need.
- Link the owning issue or pull request when it contains useful engineering
  detail.
- Keep entries concise; do not duplicate implementation notes already preserved
  in source, issues, or technical documentation.
- Record only validation actually performed. State skipped environments and
  known limitations plainly.
- Move Unreleased entries into a dated version section during release.
- Do not edit a published release entry except to correct a demonstrable factual
  or link error; annotate material corrections instead of rewriting history.
- Never claim that a tag, binary, workbook, hash, test run, or environment was
  certified unless the evidence binds it to the released source.

See [CONTRIBUTING.md](CONTRIBUTING.md) for change and evidence requirements and
[SECURITY.md](SECURITY.md) for private vulnerability reporting.

<a id="date-and-version-rules"></a>

### Date and version rules

| Rule | Standard |
|---|---|
| Version | `MAJOR.MINOR.PATCH`, without the leading `v` in headings |
| Release heading | `## [X.Y.Z] - YYYY-MM-DD` |
| Date | Gregorian calendar date in ISO `YYYY-MM-DD` format |
| Ordering | Unreleased first; released versions newest to oldest |
| Comparison | Unreleased → latest tag; each release → preceding tag |
| Patch | Backward-compatible correction or hardening |
| Minor | Backward-compatible capability |
| Major | Incompatible public-contract change |
| Pre-release | State maturity and compatibility boundaries explicitly |

A repository may remain below `1.0.0` while its supported surface is still
forming. Pre-release status does not excuse undocumented breaking changes.

<details>
<summary><strong>Entry categories</strong></summary>

<br>

| Category | Use for |
|---|---|
| **Added** | New supported capabilities, APIs, files, or tests |
| **Changed** | Changes to existing behavior, contracts, tooling, or documentation |
| **Deprecated** | Supported behavior scheduled for removal |
| **Removed** | Removed capabilities or compatibility |
| **Fixed** | Corrected defects |
| **Security** | Safely disclosed security corrections |
| **Documentation** | Material documentation-only changes |
| **Validation** | Evidence actually produced |
| **Compatibility** | Upgrade or migration effects |
| **Known limitations** | Deliberate, unresolved boundaries |

Use only the categories needed by a release.

</details>

---

<a id="unreleased"></a>

## [Unreleased]

### Added

- Several copies of the DatePicker can run in one Excel session: the add-in and
  workbooks with the picker built in, or several such workbooks
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)). Before, the second copy
  was refused. One copy serves each workbook: the one inside it, otherwise the
  add-in that started first, otherwise the copy that started first. That copy
  shows the in-grid icon and the right-click entry and holds
  `Ctrl + Shift + D` while its workbook is active; if the shortcut is off in it,
  no copy holds the key. `DP_Show`, the Ribbon and macros run in the copy that is
  called, as before. A copy never changes or removes what belongs to another
  running copy, and stopping or closing one leaves the others working. This is
  step 5b of the [coexistence design](docs/PROVIDER_COEXISTENCE_DESIGN.md). Two
  limits: a copy at `v1.3.0` or earlier must still run alone, and on the Mac a
  second copy is still refused. The new `ProviderCoexistence` suite checks the
  rule, the hand-over of the shortcut, the menus and icons, and what stays after a
  stop; the other copy is represented by its entry, not by a second VBA project.
- A `TwoProviders` regression suite runs real copies of the DatePicker side by
  side in one Excel session
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)): two workbooks with a
  copy, then an add-in and a workbook. It stops, repairs and closes either one,
  also without its teardown, and checks that the other keeps its icon,
  right-click entry, shortcut, clock and form. It also records the time one
  selection takes with no copy, one and two. The suite saves copies of the
  workbook it runs in, so **save the workbook with its macros before
  `TST_DP_RunAll`**; in a workbook that was never saved the suite records a
  failure. `tools/Certify-Excel.ps1` now saves the workbook before the run. The
  suite is in the new module `test/M_cDP_TestCoexistence.bas`, which is imported
  with the other test modules. This is step 6 of the
  [coexistence design](docs/PROVIDER_COEXISTENCE_DESIGN.md).
- `DP_TryPickDate` returns a date to your own macro or UserForm
  ([#328](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/328)). It shows the
  picker as a modal window, waits until it closes, and returns `True` and the
  chosen date, or `False` when the user closed it or an error occurred. It writes
  to no cell, needs no `DP_Start` and leaves a picker that is open as it was:

  ```vb
  Private Sub cmdCalendar_Click()
      Dim SelectedDate As Date
      If DP_TryPickDate(SelectedDate, Me.txtDate.Value) Then
          Me.txtDate.Value = SelectedDate
      End If
  End Sub
  ```

  `IncludeTime:=True` returns a time too: a day takes the time of the initial
  value or, when it has none, the current time; the **Time** button returns the
  current date and time. See
  [Return a date to your own code](README.md#return-a-date-to-your-own-code).
  **Upgrade:** import the new module `src/modules/M_DP_ModalPick.bas` together
  with the other source files; with the harness, also
  `test/M_cDP_TestModalPick.bas`. The new `ModalPick` suite covers the choices,
  the ways to leave without one, the time, an open picker and a call from a modal
  form.
- A double-click on a date cell can open the picker
  ([#99](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/99)).
  It is **off by default**, and then nothing changes. Turn it on with **Open on
  double-click**, a new option on the **Integration** tab of the settings panel,
  or with `M_Settings_SetOpenOnDoubleClick True`; the choice is saved as
  `OpenOnDoubleClick`. It works on the cells that get the in-grid icon, when the
  picker may write them. Everywhere else a double-click does what Excel does: on
  a formula, a locked cell of a protected sheet, a cell of a PivotTable, or when
  several cells are selected. A double-click that the workbook's own code has
  cancelled is left alone. With several copies only the one that serves the
  workbook answers. The new `DoubleClick` suite checks the rules; Excel raises
  the event only for a real double-click, so the event itself is a manual check.

- Every command of the picker has a key
  ([#29](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/29)). Before,
  `M` and `Y` opened the month and the year view, but only the mouse could choose
  in them, and the settings needed the mouse throughout. Now the arrows and
  `Enter` or `Space` choose a month or a year, `PageUp` and `PageDown` move by
  twelve years, and `S` opens the settings, where `Tab` moves between the
  controls, `Space` toggles, `Ctrl + PageUp` / `Ctrl + PageDown` change tab,
  `Enter` saves and `Esc` closes. The keys also work after a click on a check box,
  which used to take them away from the picker. The new
  [accessibility page](docs/ACCESSIBILITY.md) lists the keys, the focus order,
  the contrast of the colors, the limits with screen readers and the checks made
  by hand. **Upgrade:** import the new class
  `src/classes/cDatePickerKeyHook.cls` together with the other source files.

- Each release publishes a starter workbook,
  `DATETIMEPICKER-starter-vX.Y.Z.xlsm`, next to the add-in and the demo
  ([#338](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/338)): a clean
  macro-enabled workbook with every runtime component, the documented
  `ThisWorkbook` start and stop code and one **Start here** sheet. Open it,
  select a date cell and the picker is there; build your own application in it
  instead of importing twenty-nine components by hand. It has no demo, no test
  module and no Ribbon group. `tools/Build-Starter.cmd` builds it from the same
  commit as the other packages and checks that the picker starts with the
  workbook, opens and closes, and leaves nothing registered in Excel when the
  workbook closes. The release record, `release-manifest.json` and the
  verification after publication cover it, and `check_release.py` refuses a
  release from `v1.4.0` on without it.

### Changed

- The provider lease no longer locks a second copy out, so its message changed
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)). An entry point that
  cannot run now says why: a copy from an earlier release is active, or the list
  of running copies cannot be read, or this copy is not running and `DP_Start`
  starts it. `DP_RepairRuntime` repairs only the copy that is called and removes
  what closed copies left. The Ribbon **Reset** command starts a copy that is not
  running also when another one is.
- With the shortcut turned off, `DP_Start` clears `Ctrl + Shift + D` only when a
  copy of the DatePicker had bound it
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)). Before, it cleared the
  key every time, also when another tool had assigned it.
- The picker form resolves its own native window, not the first window that
  carries its caption
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)).
  `M_Window_GetUserFormHwnd` now asks the form object for its window. When the
  object gives none, it searches the UserForm frames of the current Excel
  process for the caption and accepts exactly one match; with several it
  returns no handle, and borderless styling, native drag and positioning at
  the mouse are skipped for that call, as they already are when no window is
  found. Before, the search covered every window of the desktop and took the
  first match, which could be the form of another copy of the DatePicker or of
  another Excel process. One picker in one Excel process behaves as before.
  This is step 2 of the
  [coexistence design](docs/PROVIDER_COEXISTENCE_DESIGN.md). The new
  `WindowIdentity` suite loads two instances of the picker form with the same
  caption and checks that each resolves to its own window, that the caption
  search finds a form that is alone and refuses two.
- The right-click entry records which copy of the DatePicker added it
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)). The tag
  `VBA_DATETIMEPICKER` stays, and the entry now also carries the owner token of
  the provider lease. A copy may always remove its own entry; it removes any
  other only when no running copy has that token. Before, removal deleted every
  tagged entry, and an entry left by a closed or reset copy kept the running
  copy from adding its own, so a click still called the copy that had left it.
  Such a leftover is now replaced at start and at right-click. A right-click also
  clears the entry when the setting is off. `M_ContextMenu_Update` adds nothing
  in a copy that does not serve the active workbook. This is step 3 of the
  [coexistence design](docs/PROVIDER_COEXISTENCE_DESIGN.md). The
  `ContextMenuResync` suite covers both sides of the rule.
- A copy of the DatePicker deletes only its own in-grid icons, and those of
  copies that no longer run
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)). An icon
  now carries the owner token of the provider lease, and the rule is the one of
  the right-click entry: any other DatePicker icon goes only when no running copy
  has its token. Before, saving, printing, closing or leaving a workbook
  deleted every DatePicker icon, and showing the icon took over one that another
  copy had put on the sheet. A leftover icon on the sheet is now replaced, not
  taken over. A copy that is not running creates no icon; after
  `DP_ForceReleaseProviderLease` the released copy hides its icon until it starts
  again. Shapes that are not DatePicker icons stay untouched, as before
  ([#53](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/53)). This is
  step 4 of the
  [coexistence design](docs/PROVIDER_COEXISTENCE_DESIGN.md). The `GridIcon`
  suite covers both sides of the rule.
- The provider lease is kept in one environment variable of the Excel process,
  not on a hidden command bar
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)).
  Excel keeps a separate set of command bars for each workbook window, so the
  lease could be absent from the window in front and a second copy could start
  there. The variable is the same in every window. It holds the owner token and
  the name of the workbook that contains the copy, follows that name after
  **Save As**, is never written to disk and ends with Excel. The command bar is
  still added, for copies before `v1.4.0`, which read it as a lease held by
  another copy; running such a copy together with a current one stays
  unsupported. The code is in the new private module `M_DP_Registry`, to be
  imported with the others. This is step 5a of
  the [coexistence design](docs/PROVIDER_COEXISTENCE_DESIGN.md).

### Fixed

- The picker stays readable in a dark Windows High Contrast theme
  ([#29](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/29)). The day
  numbers, the footer, the month and year views and the settings took their text
  color from Windows while their background was always white, so the text turned
  white on white. In such a theme Excel also fills transparent labels with their
  background color, which was white, so the header arrows, the year, the weekday
  names and the selected day disappeared. The text is now black in every theme
  and each label has the color of what it covers; in a normal theme nothing
  changes. The days outside the month are slightly darker, for a contrast of at
  least 4.5 : 1.
- The cover of the demo workbook fills the window
  ([#368](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/368)). Before,
  a grey area stayed beside it on a window wider than the cover, with or without
  macros, because the rows and columns around the cover were hidden. Now none is
  hidden, and the mosaic starts beside the text, reaches the top edge and runs
  past the right and bottom edges, also on a 4K screen. Its tiles are larger and
  fade into the white of the text block. The two thin bands at the top are gone,
  and the line about disabled macros runs across the mosaic. The cover that the
  add-in's **Demo** command creates changes in the same way. The text, the links
  and the printed page keep their places. Existing demo files do not change.
- A VBA project reset, or a workbook closed without `DP_Stop`, no longer locks
  the DatePicker out until Excel restarts
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)).
  After a reset the copy finds its lease again by the name of its workbook, with
  the same owner token, so its right-click entry and in-grid icon are its own
  again and `DP_Stop` and `DP_RepairRuntime` work. A lease whose workbook is no
  longer open is replaced by the next copy that starts.
  `DP_ForceReleaseProviderLease` stays as the last resort. The
  `ProviderLease` suite checks both recoveries, the rename, twelve values that
  nobody can interpret, and the lease of an earlier release.
- The right-click entry follows the name of its workbook
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)). An entry
  already in the menu was kept as it was, so after **Save As** under another name
  it still named the old file. The next right-click now corrects it. The
  `ContextMenuResync` suite covers it with an entry that has another action.
- No right-click entry stays in the other open workbooks when the DatePicker
  closes ([#356](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/356)). Excel keeps
  one set of menus per window and gives a new workbook a copy of the ones in
  front, so after `Ctrl + N` the new workbook had the entry too. Only the window
  in front was cleaned at the end. Clicking an entry left behind made Excel open
  the closed file again, with a notice about links and an error `400`. The entry
  is now removed from a window as soon as you leave it, and a right-click adds it
  again. An add-in loaded while no workbook is open adds its entry at the first
  right-click. One case remains: a workbook that a macro adds while
  `Application.EnableEvents` is off keeps its copy until a right-click there. The
  `ContextMenuResync` suite checks it with real windows and the real event.
- A copy that finds its provider lease gone and claims it again keeps its owner
  token ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)).
  Before, it took a new one. Excel keeps the lease per window, so after a
  right-click in a window opened before the DatePicker started, the copy no
  longer recognized its own lease in the first window.
- A picker form kept loaded and hidden by `DP_Preload` or `DP_Hide` now stays
  loaded when the selection changes
  ([#243](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/243)).
  Before, every selection change unloaded it, so the next `DP_Show` rebuilt
  the form from scratch and the first open was slow again. A selection change
  now closes only a visible picker, as before when `CloseAfterSelection` is
  on, and stops the live-clock timer; a selection that resolves to no single
  cell, such as a multi-cell range, keeps the hidden form too. `DP_Close`,
  `DP_Stop`, `DP_RepairRuntime`, the Ribbon **Reset** command and the
  workbook save, print, close and switch boundaries still unload the form.
  The `Manager` suite checks that a preloaded form survives resolved and
  unresolved selection changes with no timer running and that
  `Reset_DatePickerUI` still unloads it; the `LifecyclePair` and
  `RepairRuntime` suites check that `DP_Stop` and `DP_RepairRuntime` unload a
  preloaded form; the `UISmoke` suite checks the same survival for a form
  hidden by `DP_Hide` and that a visible picker still closes and unloads with
  `CloseAfterSelection` on.
- Dependabot targets the active release branch, `release/v1.4.0`
  ([#354](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/354)). Both
  ecosystems still named `release/v1.3.0`, so the updates opened after that
  release had to be moved to the new branch by hand. CONTRIBUTING names the
  same branch. The change takes effect once integrated into `main`, where
  GitHub reads the file. The `actions/create-github-app-token` pin in the
  daily traffic workflow is labelled `v3.5.0`, the version it pins; the comment
  said `v3.3.0`. That label and the two `actions/checkout` labels that stood on
  a line of their own now follow the pin on the same line, where Dependabot
  updates them with the pin.
  The tool test that compares the Dependabot target with CONTRIBUTING no
  longer names a release branch of its own, so it needs no edit at the next
  cycle.
- README names `v1.3.0` as the published release, with its certified figures. It
  still said that the release was in preparation. The user manual now describes
  `v1.4.0` and lists what differs in `v1.3.0`, INSTALLATION names the components
  that an upgrade adds, and README explains why `v1.3.0` can report another copy
  when only one is open
  ([#220](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/220)).
- README no longer says that the classification of the public surface is
  outstanding, and its certification environment includes `v1.3.0`
  ([#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25)).
- The documentation says what the holiday callback does today
  ([#365](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/365)).
  `M_Settings_SetHolidayCallback` saves the name of the callback, but the
  calendar never calls it, so a holiday looks like any other day. This was so in
  earlier releases too, and nothing said it. README and the headers of the
  procedures now do; the behavior is unchanged. Showing the holidays is planned
  with the date rules of
  [#327](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/327).

---

<a id="v1.3.0"></a>

## [1.3.0] - 2026-12-28

> 🧱 **Minor** · modular architecture release · no supported API break

Release certification of the tagged commit and both packaged hosts is recorded
in [#219](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/219).

### Added

- The demo workbook opens on a cover instead of a panel of instructions
  ([#312](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/312)). The
  **Start** sheet shows the version and source commit of the build, links to
  the project, its Releases page and the user manual, and how to start, beside
  a mosaic of cell fills generated from a fixed seed. An amber line says that
  macros are disabled: it is shown in the saved file and hidden when macros
  run, without marking the workbook as changed. A workbook created by the
  add-in's **Demo** command gets the same cover without that line. When
  macros run, the cover is zoomed to fill the window, between 50 and 200
  percent; without macros it opens at 115 percent.
- The menu under the Ribbon **Show Picker** button has **Insert Today** and
  **Insert Now** above **Reset** and **Demo**, separated from them
  ([#256](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/256)). They
  write what `DP_Today` and `DP_Now` write, on the same targets, without
  opening the picker, so a General or Text cell or a new column, which shows
  no in-grid icon or right-click entry, gets the current date or date-time in
  one click. The new callbacks `Ribbon_Today` and `Ribbon_Now` are classified
  as `callback`; existing callback names and signatures are unchanged. The
  two icons, `dp_today.png` and `dp_now.png`, are drawn by
  `tools/build_ribbon_icons.py`. The `CallbackResolution` suite runs both
  callbacks through `Application.Run` on a General and a Text cell selected
  together and compares each cell with `DP_Today` / `DP_Now`;
  `Build-Addin.ps1 -RibbonCheck` asks about the menu icons and whether the two
  items write.
- `src/public-surface.json` classifies every public declaration in the
  production standard modules once, as `supported` (46), `callback` (6) or
  `internal` (168 after the facade split below), with its signature and
  invocation channels
  ([#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25)). The new
  `check_public_surface` static gate checks it against the source, the Ribbon
  XML and the README lists. It fails on an unclassified addition, a changed or
  removed supported signature, an orphaned or unbound callback, a test seam
  outside `internal`, and a production standard module other than
  `M_DatePicker` without `Option Private Module`. `tools/check.py` now runs
  twelve gates, and the release command expects twelve.
- The `check_public_surface` gate also enforces the facade rules of
  [#55](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/55): the facade
  declares only public enums, public types and one-statement wrappers that
  delegate to `<private module>.<Name>_Impl`, and no production component
  except the add-in's `ThisWorkbook` calls a facade wrapper.
- New `CallbackResolution` regression suite. It runs each callback registered
  with Excel (`DP_Click`, `DP_OpenForActiveCell`, `M_Timer_Tick` and the three
  Ribbon callbacks) through `Application.Run` with the workbook-qualified name
  production uses, and proves each one reaches its implementation without
  lasting effects. `Ribbon_Demo` is exercised only where the demo sheet
  already exists, as in the packaged demo workbook.
- `tools/build_ribbon_icons.py` draws the Ribbon icons with the Python
  standard library, and a tool test fails when a tracked icon differs from its
  drawing in any pixel
  ([#238](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/238)). The
  Ribbon images now have a source in the repository.

### Changed

- The demo sheet reads as a first-run showcase
  ([#92](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/92)). Under
  the title band, a one-line introduction, a **Try it first** panel with three
  steps that name all four ways to open the picker, and a **What the colours
  mean** legend replace the grey instruction block. Green cells qualify for
  the in-grid icon; yellow cells do not, and the legend says the right-click
  entry and `Ctrl + Shift + D` still work on them. The protected-sheet note
  moves to **Technical Notes** at the bottom of the sheet, with a note on using
  the sheet as a checklist. A caption beside **Fill Table Column** states the
  two Table write scopes. The notes column uses "Icon appears" and "No icon"
  throughout, and the multi-cell rows name the cells to select. The
  **Fill Table Column** button sits in row 29, below a free row, as its code
  intended: removing the Table's stray first row used to move it up against
  the Table. The four sections, their cells, verdicts and Table are
  unchanged, and so are the API, callbacks and settings. The `DemoBuilder`
  suite builds the real demo sheet in a scratch workbook and checks its
  layout. The demo-sheet screenshot in README, the user manual and the project
  website shows the new layout.
- `tools/Build-Addin.cmd` and `tools/Build-Demo.cmd` run unattended
  ([#257](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/257)). They
  no longer ask the Ribbon questions or wait for a key. The reopened package is
  checked by automation instead, and each check is recorded under
  `package_checks` in `summary.json` and in `build.txt`:
  - every Ribbon callback of `customUI.xml` is a public procedure of the
    package;
  - `DP_Show` runs and loads the picker, and `DP_Close` unloads it;
  - for the demo workbook, it opens on its Start sheet, its demo sheet can be
    shown, and its **Fill Table Column** button runs a procedure of the
    package.

  Icon rendering is not observed by automation, and the evidence says so.
  `-RibbonCheck` asks the old questions. `-NoRibbonCheck` is removed:
  `tools/Release.ps1` now runs the automated checks in its builds. A compile
  that does not complete fails the build with its reason instead of asking.
- The private modules no longer depend on each other in a cycle
  ([#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24)). The
  shared constants (year range, keyboard shortcut text, theme colors, form
  name) and the two helpers every layer needs (`M_Platform_CanUseWinAPI`,
  `M_FormBridge_GetLoadedForm`) move to a new leaf module, `M_DP_Shared`. The
  setting setters (`M_Settings_Set*_Impl` and `M_Settings_UseLocalNames_Impl`)
  move to a new module, `M_DP_SettingsApply`, which stores, persists and then
  refreshes the integrations; `M_DP_Settings` keeps the state, defaults,
  persistence, getters and validation and no longer calls any integration.
  The settings globals are written only by `M_DP_Settings`, through new
  `M_Settings_Store*` procedures; the in-form settings panel uses them for its
  save and its rollback. Supported names, signatures, defaults and error
  sources are unchanged. Forms, classes and the add-in's `ThisWorkbook` stay
  the UI and event layer, which calls the modules and is called back. A new
  `check_module_deps` static gate fails on a dependency cycle between the
  private standard modules, on a private module that calls a facade
  procedure, and on a public module variable written outside its module;
  `tools/check.py` now runs thirteen gates, and the release command expects
  thirteen.
- Writing a date to a large target that holds a few formulas no longer falls
  back to one write per cell
  ([#241](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/241)). On an
  unprotected sheet each area is now filled in blocks, and only the cells
  whose formula text starts with `=` are checked one at a time. Counts,
  retained addresses and their order, the technical-failure result, the
  formula and array-formula rules and the Excel calculation and screen state
  are unchanged; protected sheets keep the per-cell path. An error raised from
  `M_WriteBack_PopulateRange` now names the source
  `M_DP_WriteBack.M_WriteBack_PopulateRange`. A new `AreaWriteBack` regression
  suite covers mixed areas, a mixed multi-area target, a protected sheet, an
  array formula and an armed fault inside an area.
- Leaving a workbook now purges the DatePicker grid icons of that workbook
  only, instead of every open workbook
  ([#242](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/242)). The
  tracked icon is still released wherever it lives, and saving, printing and
  closing still purge every open workbook. Each worksheet is now read once,
  matching the canonical and the pending icon name in the same pass, and only
  shapes that carry a DatePicker owner marker are deleted, as before. The
  unused helper `M_GridIcon_DeleteNamedShapeAcrossWorkbook` is removed. A new
  `WorkbookSwitchPurge` regression suite covers the purge scope, the pending
  name, duplicate owned icons on one sheet, foreign shapes under both names
  and the tracked-icon release.
- Production source compiles without the `demo/` modules
  ([#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86)). The
  Ribbon **Demo** command reaches the demo package by name; without
  `demo/M_DP_DEMO.bas` and `demo/M_DEMO_BUILDER.bas` it reports that the demo
  sheet is not part of the installation and creates nothing. The add-in and
  the demo workbook still include both modules, so **Demo** works as before.
  An embedded install now needs only the twenty-six `src/` components.
  `check_source` fails when production code names a demo symbol, the
  `embedded-minimum` call-check configuration is production source alone, and
  `embedded-with-demo` replaces `production-core`. `tools/Build-Addin.cmd
  -Configuration addin-without-demo` builds an add-in from production source
  alone.
- The demo builder `M_DEMO_BUILDER` is smaller and checked
  ([#93](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/93)). It
  drops 24 procedures nothing called (status bar, named inputs and validation,
  table helpers, button feedback, Forms check boxes) and their constants;
  `DEMO_Sheet_GetOrCreate` and `DEMO_Sheet_Reset` become private. Its colours
  are `DEMO_COLOR_*` constants: code that used `COLOR_INPUT`,
  `UI_COLOR_PRIMARY_BG` or `UI_COLOR_NEUTRAL_200` uses
  `DEMO_COLOR_INPUT_FILL`, `DEMO_COLOR_BUTTON_PRIMARY_FILL` and
  `DEMO_COLOR_BUTTON_SECONDARY_FILL`. Rebuilding a table in place now keeps its
  headers. A new `DemoBuilder` regression suite covers the remaining helpers,
  and `check_source` fails on a public builder member that no other component
  uses. The demo looks the same.
- The Ribbon icons are one set in the style of the in-grid calendar icon, 64 ×
  64: **Show Picker** is the in-grid calendar itself, **Reset** adds a blue
  badge with two circular arrows, and **Demo** is a presentation board with
  three people in the calendar's colours
  ([#238](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/238),
  [#247](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/247)). They
  replace three images of different sizes and styles, and are tracked as
  `src/ribbon/images/dp_show_picker.png`, `dp_reset.png` and `dp_demo.png`. A
  custom Ribbon that copied the old image names must copy the new files. The
  in-grid icon is unchanged; its reference image moves to
  `assets/DP_GridIcon_64.png`.

- `M_DatePicker` is now a thin, stable facade
  ([#55](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/55)). It keeps
  every supported enum, type, procedure and callback with the same name,
  signature and defaults; each wrapper calls its implementation in the new
  private module `M_DP_Core` (`Option Private Module`). Errors reach callers
  with the same number, source and description. `M_DP_Core` is transitional:
  [#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24) splits it
  into responsibility modules.
- The first four responsibility modules are split out of `M_DP_Core`
  ([#56](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/56)), all with
  `Option Private Module`: `M_DP_Captions` (captions), `M_DP_DatePolicy`
  (selectability and holiday callback), `M_DP_MacroNames` (workbook-qualified
  callback names) and `M_DP_Window`, which now owns every production Windows
  API declaration. Code moved unchanged; captions, date policy, callback names
  and window styling behave as before.
- The application-wide integrations are split out of `M_DP_Core`
  ([#57](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/57)):
  `M_DP_Timer` (live clock), `M_DP_ContextMenu` (right-click entry),
  `M_DP_Keyboard` (Ctrl+Shift+D), `M_DP_GridIcon` (icon shape and placement)
  and `M_DP_GridIconAsset` (embedded image). Each owns its state and verifies
  its own teardown for `DP_Stop` and `DP_RepairRuntime`; every callback
  registered with Excel still names the facade (`DP_Click`,
  `DP_OpenForActiveCell`, `M_Timer_Tick`). Behavior is unchanged.
- Settings and the write engine are split out of `M_DP_Core`
  ([#58](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/58)):
  `M_DP_Settings` owns defaults, the persistence namespace, registry load and
  save, parsing and validation; `M_DP_WriteBack` owns target resolution,
  table-column fill, range population, outcome accounting and the shortfall
  description. The `M_Settings_*` procedures and `DP_FillTableColumn` keep
  their names and signatures in the facade. The value to write is now passed
  to the write engine as an argument, so the internal `gDP_WriteValue` global
  is gone. Behavior is unchanged.
- The runtime, provider lease, picker and form bridge are split out of
  `M_DP_Core` ([#59](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/59)):
  `M_DP_Lease` owns the lease token and bar and the one admission check every
  entry path passes; `M_DP_Runtime` owns the manager object, start, stop,
  repair and the lifecycle cleanup; `M_DP_Picker` holds preload, show, close,
  hide, selection, Today and Now; `M_DP_FormBridge` owns the loaded-form
  lookup and the initial and selected-date state. Each module is the only
  writer of its state: other modules change the date state through two
  form-bridge setters, and the lease module no longer calls into the
  lifecycle. `DP_MSGBOX_TITLE` moves to `M_DP_Captions`. `M_DP_Core` keeps the Ribbon callbacks, the demo-sheet
  operations and the shared constants. Behavior is unchanged.
- Rules the calendar form ran in its code-behind move to four private modules
  the regression harness calls without opening the form
  ([#60](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/60)):
  `M_DP_DateGrid` holds the display-month range, month shifts, the first
  visible date, the highlighted date and each day cell's state;
  `M_DP_FormKeys` maps a key, its modifiers and the open panels to one
  command; `M_DP_FormLayout` holds the grid constants, the grid's width and
  bottom and the check of those constants; `M_DP_SettingsPanel` runs the
  Save icon's transaction, including the rollback when saving fails, and
  refreshes the integrations. Weekday captions move to `M_DP_Captions`. The
  form keeps its controls and runs the commands. `UF_DatePicker` shrinks from
  14,892 to 13,812 lines and from 81 to 76 procedures. Keyboard, mouse and
  calendar behavior is unchanged. Internal guard errors now name the module
  that raised them.

- When the add-in builds the demo, the new workbook starts with one **Start**
  sheet that explains it, instead of Excel's empty default sheets. The sheet
  stays because hiding the demo sheet needs another visible sheet. The
  **Fill Table Column** button on the demo sheet sits a few points lower, clear
  of the table ([#248](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/248)).

- The VBA source follows the house layout more closely, with no change in
  behavior:
  - procedure titles are centered;
  - statements sit 8 spaces in plus 4 per open block;
  - blank lines around signatures and banners follow one rule;
  - declaration groups are aligned;
  - exit and error sections are named **EXIT PROCEDURE** and
    **ERROR HANDLER**;
  - `Case` labels no longer share a line with their statement;
  - every `Select Case` has a `Case Else`;
  - event `Cancel` parameters are declared `ByRef`;
  - local variables use PascalCase names, for example `ItemLabel` instead of
    `Lbl_Item` and `FormHwnd` instead of `hWndForm`;
  - every module and procedure has a documentation header: the nine fields
    from PURPOSE to UPDATED, or a short form with at least PURPOSE and UPDATED
    for a small private helper;
    only the test module's own header keeps `=` banners.

  These are the three layout passes
  ([#278](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/278)).
- Procedures whose exit and error paths sat outside the house sections now
  have an **INITIALIZE**, an **EXIT PROCEDURE** with an explicit exit, and an
  **ERROR HANDLER**, with no change in behavior. Four helpers that report
  through out parameters (`M_ContextMenu_BarIsClean`, `M_ContextMenu_TryRemove`,
  `M_KeyboardShortcut_TryRemove`, `M_Timer_TryStop`) get the full layout.
  Procedures that arm their handler after a guard on purpose, or share one exit
  between the normal and error paths, keep that structure
  ([#282](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/282)).
- The regression harness `test/M_cDP_Test.bas` no longer needs `demo/`. It
  builds its own `TST_DP_RESULTS` sheet: same bands, columns and frozen rows,
  without the demo-only hidden columns, tab colour and window settings. The
  `DemoFastMode` and `DemoBuilder` suites moved to the new module
  `demo/test/M_DEMO_TEST.bas`. The harness runs them by name when that module
  is imported, and records "Demo suites not run" when it is not. Both release
  packages import it, so their runs keep all 41 suites. `DemoBuilder` now builds
  one template sheet itself, the build every harness run used to do, and holds
  the installed-demo probe check that was in `RibbonDemo`. A new
  `core-harness` configuration in `tools/vba-projects.json` (production source
  and harness, without `demo/`) is checked like the others and can be run with
  `tools/Certify-Excel.cmd -Configuration core-harness`
  ([#35](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/35)).
- The regression harness is split into eight modules
  ([#61](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/61)).
  `test/M_cDP_Test.bas` stays the runner, with the same entry points and
  callbacks; the run engine, result recording and shared helpers move to
  `M_cDP_TestSupport`, and the suites to `M_cDP_TestSettings`,
  `M_cDP_TestUI`, `M_cDP_TestWriteBack`, `M_cDP_TestRuntime`,
  `M_cDP_TestIntegrations` and `M_cDP_TestWindow`. Those seven modules are
  `Option Private Module`, so the macro list shows only the runner macros. The
  suites are registered once, in `TST_DP_SuiteRegistry`, which decides what
  each run dispatches; `tools/assemble_release.py` now counts the expected
  suites from those registrations. The new `TST_DP_RunSuites` runs chosen
  suites with the full setup and teardown, and records an unknown or empty
  selection as a failure. Run states, cleanup accounting and the summary cells
  are unchanged. `tools/check_source.py` checks the module layout, the macro
  list and that registry and dispatch agree. Harness procedures that lacked
  part of the documentation header now have all nine fields, with no change in
  behavior.
- The demo builder is split into five private modules
  ([#62](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/62)).
  `demo/M_DEMO_BUILDER.bas` keeps the sheet build, reset and template; the
  fast-mode transaction moves to `M_DEMO_FASTMODE`, the formatting and range
  helpers to `M_DEMO_FORMAT`, the tables to `M_DEMO_TABLE` and the shape
  buttons to `M_DEMO_BUTTONS`. `M_DP_DEMO` still composes the demo; only its
  header comments change. Builder errors name the module that now holds the procedure, for
  example `M_DEMO_FASTMODE.DEMO_FastMode_Begin`. Button actions are
  workbook-qualified procedure names without a module name, so existing
  buttons keep working. The Ribbon **Demo** message for a missing demo now
  asks for `demo/M_DP_DEMO.bas` and the `demo/M_DEMO_*.bas` modules.
  `tools/check_source.py` requires every builder module to be
  `Option Private Module` and keeps the application settings of the fast-mode
  transaction inside `M_DEMO_FASTMODE`.
- A label hook with a click action now checks the binding when it is
  initialized, not when the label is first clicked
  ([#28](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/28)).
  `cDatePickerLabelHook.Initialize` raises error `vbObjectError + 517` for a
  click handler and `vbObjectError + 518` for an action that the new
  registry in `M_DP_FormBridge` does not list; the message names the event,
  owner type, label, member and action. The check calls nothing on the form,
  so no click, drag or write-back runs. A blank action stays valid for
  hover-only and drag-only labels. A click that fails keeps its error number,
  and its source now also names the event and the handler. A suppressed hover
  or drag failure is written to the Immediate window with the event, label and
  member, and still does not interrupt the form. `DP_PICKER_ITEM_COUNT` moves
  from `UF_DatePicker` to `M_DP_FormLayout`. `tools/check_source.py` keeps the
  registry equal to the form's action router, checks that the form declares the
  hover and drag members the hook calls, and that every hook the form creates
  is stored in a hook collection. The `FormBridge` suite tests the registry and
  valid and invalid bindings on a hidden form.
- Three static checks now cover more of
  [#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15), with no new
  gate, so `tools/check.py` still runs thirteen:
  - `check_vba_jumps` also checks procedure structure: each `Sub`, `Function`
    or `Property` must be closed by the `End` of the same kind, and an
    `Exit Sub` / `Exit Function` / `Exit Property` must match its procedure;
  - `check_committed_whitespace` also checks line endings: no text file is
    committed with CRLF, VBA exports and Markdown must be text files that
    check out as CRLF and LF respectively, as `.gitattributes` declares (a
    `binary` or `-text` attribute on them fails), and working-tree mode checks
    the files on disk;
  - `check_source` rejects any workflow job other than the traffic export that
    requests the `analytics` environment, any environment not written as a
    plain `environment: <name>` or block `name: <name>` (expressions, flow
    mappings, anchors, aliases, explicit keys, continuation lines, flow-style
    jobs and indented layouts fail closed), and any other mention of `analytics` in a
    workflow; its UserForm resource checks now have negative fixtures.
- `check_vba_jumps` also checks the documentation headers
  ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)), still
  with no new gate. Every component must open with a `MODULE:` or `CLASS:`
  header naming its `VB_Name`, every procedure must follow its signature with
  a lone apostrophe, a banner, a centered UPPERCASE title and a banner, and both
  must carry the nine fields from PURPOSE to UPDATED in order, none empty, with
  one valid `YYYY-MM-DD` date under UPDATED. Every banner line must be 79
  columns. A component may add its own fields between NOTES and UPDATED. The
  gate does not judge whether an UPDATED date is still current. One procedure
  header in `M_DP_Runtime` lost a duplicated apostrophe line; no code changed.
- `check_public_surface` also checks the symbols named in the documentation
  ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)), still
  with no new gate. Every project symbol (prefix `DP_`, `M_`, `TST_`,
  `Ribbon_`, `UF_`, `gDP_`, `mDP_`, `cDP_`, or `cDatePicker`) named in a
  tracked Markdown file must still be in the code of `src/`, `test/` or
  `demo/`; a name kept only in a comment does not count. `CHANGELOG.md` is
  exempt, because it names removed symbols on purpose. The README API lists
  were already compared with the public-surface manifest (#234).
- `check_source` also enforces the workflow failure policy
  ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)), still
  with no new gate. No job may set `continue-on-error`; a step may only when its
  name says `(advisory` or a later step reads its `steps.<id>.outcome`. Run
  scripts may not turn off `errexit` or `pipefail`, discard a failure with
  `|| true`, `|| :`, `|| exit 0` or `|| echo`, or capture `$?` without reading
  it; `|| true` is allowed only when every command it rescues is `head`,
  `tail`, `cat`, `echo` or `printf`, as diagnostic output. A pipe outside
  `shell: bash` needs an unconditional top-level `set -o pipefail` before it,
  and other shells fail closed. Quoted text is not read as shell syntax. The advisory VBA call report in
  `static-checks.yml` now appends its summary even when the report fails.
- Scheduled workflows are monitored
  ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)). The new
  **Scheduled workflow health** workflow runs daily and after each monitored
  workflow completes on `main`; `tools/workflow_health.py` keeps one alert
  issue open while a scheduled workflow is disabled, its latest scheduled run
  failed, or no scheduled run has succeeded within twice its cadence plus six
  hours (54 h daily, 342 h weekly). The issue names the failed job and step,
  is updated when the problems change and is closed on recovery. The cadence
  comes from each cron, and `check_source` rejects a scheduled workflow whose
  cron is not daily or weekly, that has no name, or that the health
  workflow's `workflow_run` list does not follow. The traffic export now says
  whether an HTTP 401 or 403/404 points at a rejected key or a missing
  permission.
- `check_source` keeps secret material out of workflow logs
  ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)), still
  with 13 gates. A run script may not expand a secret or token expression
  itself, turn on shell tracing (also through `defaults.run.shell`), print or
  dump a credential held in its `env`, or encode one with `base64` unless the
  encoded value is masked before its first use, and no workflow may set
  `ACTIONS_STEP_DEBUG` or `ACTIONS_RUNNER_DEBUG`. The two
  `AUTHORIZATION: basic` headers of `daily-traffic.yml`, built from the
  base64 form of `GITHUB_TOKEN`, are now masked with `::add-mask::`.
- `check_vba_jumps` reports a stale UPDATED date in pull requests
  ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)), still
  with 13 gates: a procedure whose code changed since the base must carry a
  later UPDATED date. Comments, layout, identifier case and the house-style
  reformat are ignored, so a pure restyle keeps its date.
- `check_public_surface` ties behavioural claims in the documentation to the
  code they describe ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)),
  still with 13 gates. A manifest procedure named in a tracked Markdown file
  other than `CHANGELOG.md` records in `docs_contract` the UPDATED date its
  claims were checked against; for a facade wrapper the date is the later of
  the wrapper's and its `_Impl` procedure's. When the code changes and UPDATED
  moves, the gate lists every line naming the procedure until the claims are
  re-read and the date is updated.
- `static-checks.yml` ends with a **Static checks complete** job
  ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)). It runs
  even when another job fails or is skipped, and passes only when every other
  job of the workflow succeeded, so it can be the one required status check on
  `main`: GitHub reads a skipped required check as passing. A tool test fails
  when its `needs` list misses a job or its condition is not `always()`.
- `SECURITY.md` records the live protections of the `analytics` environment
  ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)):
  deployments limited to `main`, no required reviewers or wait timer,
  administrator bypass allowed, and the names of its one secret and one
  variable. The branch restriction was added during the inventory; before it,
  any branch could deploy to the environment.
- Tool tests now feed every non-`PASS` harness state to the release evidence
  checks ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)):
  `FAIL`, `FAIL_CLEANUP`, `FAIL_DIRTY_START`, `INCOMPLETE_SKIPPED`, a state
  added later and near misses such as `pass`. `tools/assemble_release.py` and
  `tools/check_release.py` refuse each one, and the validator refuses a record
  without its UI smoke result. The checks already compared the state with
  `PASS`; the tests keep it that way.
- The comment layout of every VBA component follows the updated house style
  ([#305](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/305)), with
  no code change: banner lines are 80 columns instead of 79, procedure and
  group titles are re-centered, and each procedure header ends with
  `' Author:` and `' Updated:` lines instead of the UPDATED field, keeping its
  date. Component headers keep UPDATED. `check_vba_jumps` enforces the new
  layout (still 13 gates) and rejects the former UPDATED field in a procedure;
  the stale-date check and `docs_contract` read the Updated line, and a pull
  request base in the former layout is still read.

### Fixed

- The demo sheet builder joins separate cells with `Application.Union`
  instead of comma-separated addresses such as `"D13,D14,D18"`
  ([#92](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/92)). In
  the Excel regression run, which reaches the builder through
  `Application.Run` on an Excel whose list separator is a semicolon, such an
  address stopped the build with error 1004. The add-in's Demo command reaches
  the same builder the same way. A tool test now rejects comma-separated
  addresses in the VBA sources.
- `tools/Release.ps1` expects the thirteen static gates that `tools/check.py`
  runs since `check_module_deps` was added
  ([#264](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/264)). It
  still required exactly twelve, so a real release stopped at step 2 on every
  clean CI report. A tool test now ties the number to the gate list of
  `tools/check_release.py`.
- Dependabot targets the active release branch, `release/v1.3.0`, again
  ([#261](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/261)). Both
  ecosystems still named `release/v1.2.3`, which was deleted after that
  release, so no dependency update had been proposed since 2026-11-09. A tool
  test now fails when a `target-branch` differs from the release branch
  CONTRIBUTING names as current. The change takes effect once integrated into
  `main`, where GitHub reads the file.
- Two post-merge review findings from the v1.3.0 tracker audit
  ([#301](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/301)):
  the demo builder suite no longer clears and deletes a `TST_DP_TEMPLATE`
  sheet that was already in the host workbook (it records a failure and
  leaves the sheet as it is), and the `picker_opens` package check of
  `tools/Build-Addin.ps1` requires the picker to be visible after `DP_Show`,
  because `Workbook_Open` may preload the form hidden and a loaded form proved
  nothing. `tools/README.md` lists the remaining limits of the static
  checkers that the same audit found.
- The `picker_opens` package check reads the form's `Visible` property through
  `IDispatch`
  ([#335](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/335)).
  PowerShell's COM adapter has no type information for a VBA UserForm reached
  through Excel and read the property as `$null`, so the check reported the
  picker as hidden after `DP_Show` and stopped the first certification run of
  the candidate, although the form was shown. A value that is not a Boolean is
  now reported as `unreadable`.
- `tools/assemble_release.py` accepts the demo package run, which has more
  assertions than the source run
  ([#350](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/350)). The
  `CallbackResolution` suite exercises `Ribbon_Demo` only where the workbook it
  would use holds the demo sheet, which is the packaged demo workbook, so that
  run has four more assertions in each pack. The tool required every package
  run to equal the source run and stopped the release of the candidate at the
  evidence step. The demo package's expected totals are now the source totals
  plus the assertions of that section, counted from the candidate's source; a
  missing section, a section without assertions or one with a loop is refused,
  and the add-in package still has to equal the source run.

### Documentation

- README **Public API** lists the supported surface and the callbacks from the
  manifest, adds the settings setter and getter pairs, and separates the
  internal maintenance helpers and test seams. CONTRIBUTING describes the
  manifest, the `Option Private Module` rule for implementation modules and the
  facade dependency rule. README and INSTALLATION list `M_DP_Core` and the
  other `M_DP_*` modules, and describe the facade.
- CONTRIBUTING (Final-head review) asks to mark a draft pull request ready
  for review before its final review, wait until every review of the head has
  finished, and look again after the merge; the RELEASING tracker audit looks
  for threads posted after a merge
  ([#301](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/301)). The
  ready-for-review step starts a review on its own, and in v1.3.0 nine
  findings arrived on merged heads that way.
- SECURITY names GitHub private vulnerability reporting, now enabled for the
  repository, as the first private channel for vulnerability reports, with
  email as the alternative
  ([#273](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/273)).
- README shows the OpenSSF Best Practices **passing** badge, linked to the
  project's self-certification
  ([#275](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/275)).
- Every procedure in `src`, `test` and `demo` now has all nine documentation
  header fields, from PURPOSE to UPDATED
  ([#236](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/236)). The
  last three gaps were two grid-icon cache helpers and the write-back address
  counter, whose body also moves to the section layout; no executable statement
  changes.
- RELEASING adds the wiki to the release procedure
  ([#299](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/299)).
  Section 4 reviews the wiki pages the release affects against the frozen
  release branch and prepares the edits and the `UPDATE_NOTES` section without
  publishing them. Section 11 publishes them after the GitHub Release, with
  each page stamped with the release and the certified commit. The final
  checklist and the certification record gain a wiki row, and CONTRIBUTING asks
  pull requests to name the wiki pages they make wrong.
- RELEASING adds a release tracker audit to the freeze, before the integration
  PR is merged ([#301](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/301)).
  It re-checks closed and open milestone issues, release pull request threads and
  Final-head records, and the repository text, and records the result in the
  certification record. The final checklist gains a row and CONTRIBUTING points
  to the audit.
- RELEASING section 1 has an optional style and performance review of the VBA
  changed since the previous tag
  ([#308](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/308)),
  referenced from freeze step 1 without renumbering the steps. It covers what
  the gates do not check, the slow patterns to look for on frequent paths, and
  where findings go. It is not part of certification.
- Each release from v1.3.0 publishes `release-manifest.json`
  ([#16](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/16)). It
  records the certified commit and the SHA-256 of every source, test and
  build-tool file at that commit, with its role (VBE import, document module,
  Ribbon package part, tooling), and of each published file, including
  `release-evidence.json`. `tools/assemble_release.py` writes it,
  `tools/Release.cmd` publishes it, and `tools/check_release.py` recomputes it
  and checks that both packages carry the Ribbon parts byte for byte; the
  **Verify published release evidence** workflow checks the published one.
  RELEASING documents the format, and SECURITY shows how to check a download
  and its source against it.
- Each built package carries its build stamp
  ([#16](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/16)): custom
  document properties `DateTimePicker.SourceCommit`, `DateTimePicker.Version`
  and `DateTimePicker.BuildTime` (UTC), visible in Excel under File > Info >
  Properties > Advanced Properties. `tools/stamp_package.py` adds them;
  `tools/Build-Addin.ps1` runs it after removing the build-machine metadata and
  before hashing, and `tools/check_release.py` refuses a v1.3.0 or later
  package whose stamp does not name the release commit and version. The stamp
  is diagnostic; the manifest's hashes remain what verifies a file.

### Compatibility

- **`Ribbon_HideDemo` is removed.** It was never bound in the shipped Ribbon,
  and the **Demo** button (`Ribbon_Demo`) already hides a visible demo sheet. A
  custom Ribbon that bound it can bind `Ribbon_Demo`, which toggles the sheet.
- **`DP_DemoSheet_Show` is removed.** Nothing called it, and `Ribbon_Demo`
  shows the demo sheet itself. A macro or `Application.Run` call that named it
  must use the Ribbon **Demo** button instead.
- Classification decisions, with no signature change:
  - `M_GridIcon_PurgeAll` is supported API, because the documented host
    template calls it before save and print.
  - `M_Picker_EnsureManager`, `M_ContextMenu_Update` and
    `M_KeyboardShortcut_Update` are internal maintenance helpers, as the
    `1.2.2` notes already stated for `M_Picker_EnsureManager`.
  - `M_WriteBack_Apply` and `M_Window_RemoveTitleBar` are internal. Hosts
    write through `DP_FillTableColumn`, `DP_Today` or `DP_Now`;
    `DP_WindowStyleResult` and `DP_WriteAction` stay supported.
- **Embedded source needs twenty-two more modules.** Import `M_DP_Core.bas`
  and the twenty-one other `M_DP_*.bas` files from `src/modules/` beside
  `M_DatePicker.bas` (INSTALLATION lists them in order); an upgrade replaces
  `M_DatePicker` and adds the twenty-two. `M_DP_Shared` and
  `M_DP_SettingsApply` are new in this release
  ([#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24)). Host code that uses the supported API needs no change.
- **Internal symbols are no longer visible outside the project.** The
  nineteen internal parameterless procedures, including three test seams, no
  longer appear in Alt+F8, and another VBA project that referenced the add-in
  can no longer reach internal constants, global variables or helpers. They
  were never supported API. Alt+F8 now lists only the facade's supported
  commands and the `DP_Click`, `DP_OpenForActiveCell` and `M_Timer_Tick`
  callbacks. The maintenance helpers remain callable from the Immediate window
  of the project that holds the DatePicker.

---

<a id="v1.2.3"></a>

## [1.2.3] - 2026-11-16

> 🩹 **Patch** · user-facing consistency and Ribbon source release · no supported API break

Release certification of the tagged commit and both packaged hosts is recorded
in [#122](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/122).

### Added

- `tools/Release.cmd` (`tools/Release.ps1`) runs RELEASING sections 5 to 11
  from one command on the exact `main` commit
  ([#222](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/222)). It
  runs a preflight, takes the static gates from the CI report of the same
  commit, runs the Ribbon check, both source runs, both package builds and
  package runs, and the manual PDF. It records the six manual checks as not
  run, assembles the evidence, asks for the tag, tags, publishes and validates
  the downloaded release; nothing else is asked (`Build-Addin.ps1
  -NoRibbonCheck`). `-DryRun` stops before the tag. A cleanup call refused
  because Excel has already exited is logged, not counted as a failure.
  The user manual PDF comes from the new **User manual PDF** workflow, which
  renders it for every push to `main` and the release branches and every pull
  request: the release host's managed Chrome and Edge refuse the DevTools
  connection that headless printing needs. `-Resume <folder>` continues a
  run that stopped, keeping the steps that passed; the files to publish are
  always checked against the evidence again before the confirmation.
  `release-check.yml` now also runs on its own when a release is published,
  reading the candidate from the tag and the record from the release's
  `release-evidence.json` asset.
- `tools/Build-Demo.cmd` (`tools/Build-Addin.ps1 -Demo`) builds the demo
  workbook `DATETIMEPICKER-demo-vX.Y.Z.xlsm` from a clean checkout, with the
  add-in's modules, `ThisWorkbook` code and Ribbon, sanitized and reopened for
  a check ([#222](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/222)).
  Its content comes from the new `DP_Demo_PrepareReleaseWorkbook` and
  `DP_Demo_CreateStartSheet` in `demo/M_DP_DEMO.bas`: the demo sheet, very
  hidden as `Workbook_Open` leaves it, behind a **Start** sheet that says how
  to open it and names the version and commit. The v1.2.2 demo workbook had
  instead kept a leftover `TST_DP_RESULTS` sheet as its only visible sheet.
  Build-Addin's reopening now sets `AutomationSecurity` to Low for its own
  Excel instance, so the package's macros run without a Security Notice.
- `tools/Certify-Excel.cmd -Package <file>` runs the regression pack inside a
  built `.xlam` or demo `.xlsm` (RELEASING §7, step 10;
  [#222](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/222)). It
  runs `TST_DP_RunAll` and `TST_DP_RunAll_WithUISmoke`, each in a new Excel
  instance with the package open read-only, never saves it, and fails if the
  package's SHA-256 changes. The harness now writes the suites dispatched and
  completed to `K9:K10` of `TST_DP_RESULTS` and as a `Harness | Suites` row, and
  both source and package runs fail when a dispatched suite did not complete.
  The summary line keeps its format.
- `tools/assemble_release.py` builds `release-evidence.json`, the annotated
  tag's message and the GitHub Release notes from the recorded evidence
  folders, the candidate's own CHANGELOG and harness, the static report and the
  operator's manual answers
  ([#222](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/222)). It
  cross-checks one candidate SHA, clean trees, PASS results and each package's
  SHA-256 across build, test and asset; takes each pack's expected total from
  the source run of the same commit and the expected suites from the harness;
  validates the record with `check_release.py`; and never overwrites output.
- One-command add-in build with its Ribbon, `tools/Build-Addin.cmd` with
  `tools/Build-Addin.ps1`, for Windows hosts ([#208](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/208)). From a clean checkout it:
  - checks `src/ribbon/`;
  - imports the `packaged-hosts` modules into a new workbook, writes the
    tracked add-in `ThisWorkbook` code into its workbook module and compiles;
  - saves an `.xlam`, injects `src/ribbon/` into `customUI/` with the root
    relationship, and records the package's size and SHA-256;
  - reopens the package in a fresh Excel instance, records the operator's
    check of the three Ribbon icons and of Show Picker, and confirms the hash is
    unchanged.

  The injection is done by `tools/build_ribbon_package.py`. It copies the parts
  byte for byte, refuses a package that already has a Ribbon, and is tested in
  the `tool-tests` gate. This is the clean-build evidence #90 needs.
- The add-in's `ThisWorkbook` code is now tracked source,
  `src/addin/ThisWorkbook.cls` ([#211](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/211)). Until now it existed only inside the
  published package, so the add-in could not be rebuilt from the repository as
  RELEASING §7 requires. The code is that of `DATETIMEPICKER.v1.2.2.xlam`:
  - `Workbook_Open` hides the demo sheet and calls `DP_Start` and
    `DP_Preload`;
  - `Workbook_BeforeClose` hides the demo sheet and calls `DP_Stop`;
  - `Workbook_BeforePrint` closes the picker and purges grid icons.

  The file is listed under `document_modules` in `tools/vba-projects.json`. It
  is never imported as a component: `tools/Build-Addin.ps1` copies its code
  into the workbook's own module, and the advisory call checker counts it as
  covered without analyzing it.
- One-command Excel regression run, `tools/Certify-Excel.cmd` with
  `tools/Certify-Excel.ps1`, for Windows hosts. From a clean checkout it starts
  its own Excel instance, imports the `packaged-hosts` modules of
  `tools/vba-projects.json` into a new workbook, compiles the project, runs
  `TST_DP_RunAll` (or the UI-smoke variant) through a generated error-handling
  wrapper, and writes an evidence folder outside the checkout with the commit
  SHA, the host, the harness summary line verbatim and every result row. It
  reads the Trust Center settings and never changes them. It does not replace
  the manual matrices of a release certification
  ([#196](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/196)).

- Markdown link checking, `tools/check_markdown_links.py`, with fixtures.
  A new `check.py` gate resolves every relative link and heading anchor in
  tracked Markdown offline, using GitHub's heading-slug rule. A weekly
  **External Markdown links** workflow reports dead external links
  ([#152](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/152)).

- Advisory project-wide VBA call checker, `tools/check_vba_calls.py`, with its
  configuration manifest `tools/vba-projects.json` and fixtures
  (`tools/test_vba_calls.py`). It resolves direct, module-qualified and typed
  class calls, private access, ambiguity between standard modules, argument
  counts and named arguments, property accessors and literal dynamic targets,
  per VBA project configuration and conditional-compilation environment.
  Unresolvable cases are reported as unknown. It is a diagnostic aid for the
  module split (#24), not a release gate: `check.py` does not run it and the
  static workflow reports it without blocking.

- Diagnostic package inspector, `tools/inspect_vba_package.py`, with fixtures
  (`tools/test_inspect_vba_package.py`), for the automatic-startup investigation
  (#113). Without opening Excel, it reads a built `.xlam`/`.xlsm` with the
  standard library and reports the package hash, every embedded module including
  `ThisWorkbook`, the startup hooks that reach `DP_Start`, and how each module
  compares with the exported source at a stated revision. Failed or incomplete
  extraction never yields a clean result. It is not a release gate and not
  runtime evidence.

- New `.github/scripts/check-ribbon-resources.py` and the **Check Ribbon
  resources** workflow fail a pull request or release push when the Ribbon XML
  references a custom image with no mapping, when a mapping targets a file
  outside `src/ribbon/` or one Git does not track, or when a part's namespace
  does not match its file name. It fails on the `v1.2.2` tree and passes now.

- Added portable source and release-evidence tooling adapted from the Excel VBA
  template, with CI reports, workflow validation and CodeQL for the tooling.
  One local command checks the repository; release records preserve accepted
  manual limitations separately from passed tests.

### Changed

- Static repository checks and CodeQL now run on pull requests to any base, so
  a pull request stacked on another task branch is checked too. Pushes still
  run only on `main`, the release branches and `v*` tags, which is where the
  release check reads the static-checks run. A new tooling test fails if either
  workflow's push filter drops `main` or a release branch, if `pull_request`
  regains a branch filter, or if static checks skip a job by event
  ([#199](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/199)).

- The daily traffic export authenticates with a GitHub App instead of a
  long-lived personal access token. The App has only `Administration: read`
  on this repository; its private key lives in the `analytics` environment,
  reaches only the token step, and the minted token, seen only by the fetch
  step, expires within an hour and is revoked when the job ends. SECURITY
  documents the credential and its rotation. The workflow's inline history,
  badge and alert logic moved to the tested `tools/traffic_export.py`, with
  byte-identical output
  ([#147](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/147)).

- CodeQL now also scans the GitHub Actions workflows (the `actions`
  language), on push, schedule and pull-request runs; pull-request analysis
  stays read-only. The eligibility job has a timeout like the analysis jobs
  ([#151](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/151)).

- The Python tooling is now checked by Ruff and strict mypy, configured in
  `pyproject.toml` and installed in CI from the hash-locked, wheels-only
  `tools/requirements-lint.txt`, which Dependabot keeps current. The tools
  gained type annotations, with no behaviour change and no suppressions
  ([#149](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/149)).

- CI runs the tooling on Python 3.13 instead of 3.10, which reaches end of
  life in October 2026. The documented minimum is now Python 3.11, and a
  separate job runs the tooling tests and fixtures on 3.11 so the minimum is
  tested, not only stated
  ([#148](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/148)).

- The project license changes from MIT to the
  [Apache License 2.0](LICENSE), with a [NOTICE](NOTICE) file. Releases up to and
  including `v1.2.2` were published under the MIT License, which continues to
  apply to them.

- RELEASING §9 now writes the annotated tag message from a template: certified
  SHA, verbatim runner totals for both hosts, fixed issues, a mandatory
  `Deviations:` line and the evidence issue. The previous one-line message left
  the `v1.2.2` tag with a title only. It also records that the GitHub Release
  form creates a lightweight tag.

- The Ribbon **Reset** command starts the runtime with `DP_Start` when no
  provider holds the lease, instead of refusing a repair. A copy whose
  `Workbook_Open` did not start the runtime can now be recovered in one click.
  Reset never takes over a lease another provider holds.

- The release procedure and certification template now treat RibbonX as an
  Open XML package input, separate from VBE/VBA source. `src/ribbon/customUI.xml`,
  its relationships/package metadata and every custom image it references must
  come from the candidate; a missing part or resource blocks the build; and the
  packaged Ribbon's images and callbacks must be verified directly, because
  **Debug → Compile VBAProject** cannot see Open XML parts
  ([#91](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/91)). All three
  custom Ribbon images and their relationship part are now tracked. Evidence
  that a clean package built from these inputs renders all three images remains
  outstanding under [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90).

- Aligned core issue labels with the Excel VBA repository template, preserved
  DateTimePicker labels, and added automatic label sync and drift detection.
  Standardized traffic workflow permissions, runner and action pin; enabled
  weekly GitHub Actions dependency updates.

### Fixed

- Release packages no longer carry details of the machine and account that
  built them. Excel records the save folder, the author, a Microsoft Purview
  sensitivity label, document-library metadata and the printer's settings in
  every workbook it saves, and every package published up to v1.2.2 carried
  them. The new `tools/sanitize_package.py` removes them; nothing else in the
  package changes, and `xl/vbaProject.bin` stays byte-identical.
  `tools/Build-Addin.cmd` runs it before reopening and hashing the add-in, and
  `tools/check_release.py` refuses a package that still carries any of it
  ([#221](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/221)).
- The nine packages already published for v1.1.0 to v1.2.2 were replaced on
  2026-11-15 by copies cleaned with `tools/sanitize_package.py`. Asset names,
  tags and `xl/vbaProject.bin` are unchanged, so the code is the same; only
  the SHA-256 of each file changed. A hash quoted before that date, in an
  issue, a pull request or certification evidence, is the hash of the original
  file. Each release's notes list both values
  ([#221](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/221)):

  | Release | Asset | SHA-256 before | SHA-256 now |
  | --- | --- | --- | --- |
  | v1.1.0 | `DATETIMEPICKER.xlam` | `05df5410…c91c` | `26d2c71d5eaa1844dd7d2cf63914ba9563d0aae614d25347faf9698fa8fbcf24` |
  | v1.1.1 | `DATETIMEPICKER.v1.1.1.xlam` | `ee6c003a…a35b` | `830306942fb56228d0fe4b2e1d1f9a8b7c5ee592e973a2d5af1307e3a39a2688` |
  | v1.1.1 | `DATETIMEPICKER.demo.-.v1.1.1.xlsm` | `36a1bd1d…4a0d` | `4d9655e419ff7d14d896da5fbfac79d769ae826b6b9811f01464a73cad01749a` |
  | v1.2.0 | `DATETIMEPICKER.v1.2.0.xlam` | `69d83687…ef66` | `9023e94b727e05072a735ae8292cb627ba078382a1d5b0d1468cb7dfba9e961e` |
  | v1.2.0 | `DATETIMEPICKER-demo-v1.2.0.xlsm` | `a7163ab8…9f8f` | `5321104469a130f594b3008ec3a5c598aa7424ba41c7f7ec6aa37b9802781fb9` |
  | v1.2.1 | `DATETIMEPICKER.v1.2.1.xlam` | `f8e6a812…db78` | `59b17a47f832ad161fd1bc042b0d8b382c399b2f303f3c651363f2da9bf79e7e` |
  | v1.2.1 | `DATETIMEPICKER-demo-v1.2.1.xlsm` | `26f112cc…4bb6` | `3b7ba05335cf220d05676a96b2f86b756d536d2d42836e45c5ca462a777499df` |
  | v1.2.2 | `DATETIMEPICKER.v1.2.2.xlam` | `e7b26ba6…510b` | `eec4217e4f6333661fc35c16922fb19f4f06409bb6dae0a31c9c4a5eccee59e1` |
  | v1.2.2 | `DATETIMEPICKER-demo-v1.2.2.xlsm` | `5e0b97f3…8e7c` | `ab376ca659392a185bd33f42e26c4068568fb07b0be59f553a8d88b44edbb935` |

- `tools/Certify-Excel.ps1` and `tools/Build-Addin.ps1` no longer report PASS
  when Excel cannot be closed. A workbook `Close` or an Excel `Quit` that
  failed was only written to `session.log`, so a run could pass while Excel
  was still running or still held the package open. Both scripts now close
  Excel through `tools/ExcelCleanup.psm1`, which tries every step even after a
  failure and returns each failure. The failures are recorded under `cleanup`
  in `summary.json`, listed as reasons, shown as `Excel cleanup:` in the
  evidence text, and give FAIL and exit code 1. An error that stopped the run
  earlier is kept. `tools/Test-ExcelCleanup.ps1` checks this without Excel
  ([#196](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/196)).
- Building the demo sheets and the harness result sheet no longer depends on
  the default printer. `DEMO_Sheet_BuildTemplate` reset the sheet with every
  option, including page-break removal, which makes Excel query the default
  printer's driver; with a slow or sleeping network printer that raised a
  printer prompt in every Excel regression run. The template now resets the
  sheet without touching page breaks; `DEMO_Sheet_Reset` keeps its signature
  and still removes page breaks for a caller that asks for it.
- The keyboard shortcut, right-click and grid-icon setters
  (`M_Settings_SetEnableKeyboardShortcut`, `M_Settings_SetShowRightClick` and
  `M_Settings_SetShowGridIcon`) no longer change shared Excel state from a copy
  that does not own the runtime. Such a copy could rebind `Ctrl + Shift + D`,
  or add and remove the owner's right-click entry and grid icons. The setters
  still validate, store and save the value in every copy; only the owning copy
  applies it. Under another copy's lease they report the provider-conflict
  refusal, as the entry points do. While no copy holds the lease they show
  nothing, write one Immediate Window line, and `DP_Start` applies the saved
  value. The `RuntimeAdmission` suite drives all three setters under a foreign
  lease, with no lease and as the owner
  ([#194](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/194)).

- Two messages still used the old "DatePicker" name: the provider-conflict
  refusal now reads "Another copy of the Date / Time Picker is already
  active", and the demo-sheet error names the Date / Time Picker demo sheet.
  The demo's **Fill Table Column** error box is titled "Date / Time Picker"
  like every other message, instead of the internal procedure name. The demo
  sheet's second multi-cell scenario named a contiguous range (D25:D27) as a
  discontiguous selection and expected it to be refused; it now asks for D25
  and D27 with Ctrl+click and expects both areas written and D26 unchanged,
  which is how write-back treats a multi-area selection
  ([#182](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/182)).

- The demo sheet's instructions now say "Date / Time Picker" instead of
  "DatePicker". Step 2 lists every way to open the picker: the in-grid icon,
  the right-click entry, `Ctrl + Shift + D` and the Ribbon's **Show Picker**
  button ([#213](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/213)).
  The in-grid icon's alternative text is unchanged: `DatePicker Grid Entry
  Point` is the prefix of the icon-ownership marker, not a caption.

- Demo builder buttons: `DEMO_Btn_AddGrid` passed a fill colour into
  `DEMO_Btn_Add`'s `IsPrimary` parameter, so every grid button came out
  primary whatever its specification. Grid specifications now take an
  optional `IsPrimary` Boolean in place of the colour, and any other value
  raises instead of being silently converted. Buttons created without an
  action no longer point at a missing macro: the new placeholder
  `DEMO_DEMOButton_NotAssigned` says that the button has no action yet
  ([#183](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/183)).

- Corrected advisory call-checker completeness, oversized Ribbon diagnostics,
  label-policy defaults and workflow/documentation mismatches
  ([#180](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/180)).

- Fixed label drift checks for valid label names containing pipes or backticks
  by comparing structured canonical plans instead of parsing Markdown reports
  ([#119](https://github.com/danielep71/VBA-DATETIMEPICKER/pull/119)). Added clean, drift and failure regression fixtures.

- The Markdown link gate decodes backslash escapes, as GitHub does. A valid
  link such as `[guide](guide\(v2\).md)` was reported as missing, and an
  escaped character in a heading, as in `DP\_Start`, produced the wrong anchor.
  Escaped backticks are also handled when identifying inline code spans
  ([#175](https://github.com/danielep71/VBA-DATETIMEPICKER/pull/175)), so links outside code remain checked and code examples stay
  excluded.
  HTML attributes and autolinks are still taken literally
  ([#171](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/171)).

- The advisory VBA call checker misses fewer defects
  ([#134](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/134)):
  project-name patterns now match case-insensitively, as VBA names do (also in
  the package inspector); a literal `Application.Run`-style target qualified by
  a known standard module is checked whatever the member's name; recursive
  calls are argument-checked, while a Function's own name used as its return
  value is not; and a class without a default instance used as a receiver is
  reported as the new `VBA-CALL-005`. Each fix has positive and negative
  fixtures. The checker stays advisory and is not a release gate.

- Package inspector review corrections ([#131](https://github.com/danielep71/VBA-DATETIMEPICKER/pull/131), following
  [#129](https://github.com/danielep71/VBA-DATETIMEPICKER/pull/129)): trace calls evaluated in `If` and
  `ElseIf` conditions, treat `AddressOf` operands as unknown dispatch rather than
  execution, and report malformed or prohibited Ribbon XML as structured
  extraction failures. Added regression fixtures for all three cases.

- The right-click entry is restored when it is missing after Excel startup.
  Loaded from an **At startup, open all files in** folder, the add-in started
  and owned the runtime, yet by the first right-click its entry was gone from
  every `Cell` menu and its provider lease bar, also a temporary command bar,
  was gone too. The manager now handles `SheetBeforeRightClick`: a copy that
  still holds its owner token reclaims the lease if it is free, then re-adds a
  missing entry before the menu opens, only while the right-click setting is
  enabled. `DP_Stop` reclaims a vanished lease the same way and never shows the
  refusal message at exit. A lease held by another
  copy is never taken. What removed the command bars at startup was not
  identified
  ([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113)).

- The right-click entry now appears in **Page Layout** view. Excel has more
  than one command bar named `Cell`, and registration by name reached only the
  first (Normal view). Registration, removal and teardown verification now
  cover every bar named `Cell` or `List Range Popup`
  ([#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114)).

- `DP_Stop` never shows "Another copy of the Date / Time Picker is already
  active" at Excel exit. A stop by a copy that cannot prove ownership touches
  nothing and writes one Immediate Window line; a copy whose lease bar vanished while it
  held its token reclaims the free lease and stops as the owner
  ([#115](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/115), [#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113)).
  Provider conflicts are still reported when a copy starts or opens the picker.

- The Ribbon **Reset** command no longer reports "repair completed
  successfully" after a refused repair. It reads the recorded lifecycle outcome
  of the operation it ran instead of inferring success from a normal return
  ([#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89)).

- The component now shows one name everywhere: **Date / Time Picker**. The
  Ribbon group (`DateTime Picker`), the right-click entry (`Date Picker`), the
  picker window title (`DATETIME PICKER`) and the demo sheet's title band now
  match the message boxes, README and Wiki ([#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88)). The regression pack asserts
  the runtime window title and every right-click entry's caption against
  `DP_MSGBOX_TITLE`, and still resolves the picker's native window by its new
  title.

- The repository now holds the complete Ribbon source, recovered from the
  published `v1.2.2` add-in ([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90)). `src/ribbon/` mirrors the package's
  `customUI/` folder: `customUI.xml`, `_rels/customUI.xml.rels` (image id to
  file mapping) and `images/` with `DP_GridIcon_64.png`, `reset.png` and
  `demo.png`. Before this, the repository tracked only an Office 2010
  `customUI14.xml` that no release had shipped, and none of the images or the
  mapping. `.gitattributes` checks the Ribbon parts out with CRLF, so a checkout
  reproduces the shipped bytes; the relationship part is stored with LF in
  Git's index, as the repository's text policy requires (this corrects the
  "byte for byte" wording of the commit that added it).

### Documentation

- The demo-sheet screenshot, `assets/datepicker-demosheet.png`, shows the
  current sheet ([#214](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/214)).
  The old one showed the `DATETIME PICKER` title, a removed diagnostics step,
  and a multi-cell scenario expected to be refused, which #191 corrected. The
  new one shows the Date / Time Picker title and instructions, the D25/D27
  scenario and the **Fill Table Column** button. README, the project website
  and the user manual show it.
- A user manual for people who use the picker in Excel, not for developers:
  [`docs/USER_MANUAL.md`](docs/USER_MANUAL.md) ([#209](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/209)). It covers:
  - installing the add-in;
  - the four ways to open the picker;
  - the day, month and year views, Today and Time, and the keys;
  - what is written where, which cells are kept, and what the messages mean;
  - the settings and where they are kept;
  - the demo sheet;
  - troubleshooting, including the "another copy" refusal.

  Each statement was checked against the source. From `v1.2.3` each release
  also publishes it as `DATETIMEPICKER-user-manual-vX.Y.Z.pdf`, rendered by the
  new `tools/render_manual.py`. The PDF has page numbers, bookmarks, and a table
  of contents with the page of each section. The tool uses Python-Markdown and
  pypdf from the hash-locked `tools/requirements-docs.txt`, and headless Chrome
  or Edge.
  README, INSTALLATION, RELEASING §7, the certification template and the
  project website link to the manual.
- The social preview now has an editable source, `assets/social-preview.svg`,
  rendered to `assets/social-preview.png` (1280×640). The old PNG had no source
  and still showed `v1.0`. The new artwork follows the README's, draws the month
  view after the real form and carries no version number. `assets/README.md`
  documents the fonts and the render command. The landing page's `og:image`
  points to the new file. `images/`, which held only the old preview and an
  unused older copy of the README's hero image, is removed.
- CONTRIBUTING's final-head review rule lets an unchanged sync pull request
  name the integration's review instead of requesting a new one: its head is
  the integration merge commit, its diff against the release branch is empty,
  and the integration review covered the same tree. CI still runs, a sync that
  changes any file is reviewed as usual, and a review is still renewed after a
  rebase. The pull-request template points to the rule
  ([#200](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/200)).

- Aligned the release procedure and certification template with the evidence
  validator: certify the integrated main SHA, record both required packages,
  per-host environments, harness totals and six manual records, and retain a
  separate mandatory Ribbon-resource result
  ([#178](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/178)).

- Added the GitHub Pages project website (`index.html` and `.nojekyll`), with
  installation guidance, feature descriptions and repository links
  ([#135](https://github.com/danielep71/VBA-DATETIMEPICKER/pull/135), merged into `main` and brought into `release/v1.2.3` by
  [#140](https://github.com/danielep71/VBA-DATETIMEPICKER/pull/140)).

- Reconciled contribution rules, issue-form branch names, traffic credentials
  and Dependabot scope; CI pins Node.js 24 LTS
  ([#179](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/179)).

- Reconciled superseded Unreleased claims, categories and references
  ([#181](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/181)).

- The project website now names the Apache License 2.0 in its page
  description, hero line, "Can I adapt it?" answer and footer, which still said
  MIT after the relicensing. The FAQ also mentions keeping the NOTICE file when
  redistributing
  ([#144](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/144)).

- The README stars badge links to the repository page instead of its
  stargazers list, which GitHub answers with 404 for signed-out visitors. The
  new external-link check reported it
  ([#152](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/152)).

- CONTRIBUTING describes the release-branch merge flow: task pull requests
  into `release/vX.Y.Z` with `Resolves #N`, issues closed by hand after
  verification, an integration pull request into `main` with `Refs #N` and a
  merge commit. Sync PRs apply only when the release branch lacks main commits;
  recreation at main already synchronizes it. Dependabot now targets the
  active release branch. After an integration deletes and recreates the
  release branch, open pull requests that GitHub moved to `main` are set back
  to it
  ([#154](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/154)).

- CONTRIBUTING and the pull-request template add a final-head review
  record: before a merge, the pull request names the reviewed head SHA, the
  review and the static-checks result for that SHA, and any push sends it back
  for review. Dependency-bump bot pull requests are exempt and verified by pin
  and CI instead. The template no longer says that no hosted static gate exists
  ([#153](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/153)).

- The bug-report and feature-request templates are now issue forms. The
  core facts are required fields, and every report records a priority, a
  target end date (`YYYY-MM-DD` or `none`) and its dependencies. The optional
  subsystem checklists moved unchanged to `docs/BUG_REPORT_DETAILS.md` and
  `docs/FEATURE_REQUEST_DETAILS.md`, which the forms link to
  ([#150](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/150)).

- SECURITY now states that `main` can carry merged, unreleased work and that only
  the latest tagged release is the supported source; it previously said `main`
  always matches the latest tagged release.

- Corrected the README add-in installation example to the published `v1.2.2`
  filename and reconciled release status after PR #111. Distinguished verified
  publication/hash facts from reported runtime results and the outstanding
  certification evidence in [#63](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/63).
  This documentation-only follow-up does not change the published tag or assets.

- The README Quick start lists the two `demo/` modules needed to compile,
  the three custom Ribbon images and the correct `DP_WriteResult` field order.
  INSTALLATION quotes the provider-refusal message and Windows unblock wording.
  The optional bug-report details document the `TechnicalFailure*` fields.
  The historical compile dependency is identified as introduced in the `v1.2.0`
  cycle, not present at `v1.1.1`.

- Recorded the administrative closure of the `v1.2.2` certification issue ([#63](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/63), 2026-10-01) in the
  README release status and the `[1.2.2]` notes. Issue #63 was administratively closed with
  explicitly accepted deviations; full certification remains incomplete: the manual matrices for [#50](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/50), [#27](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/27) (full real-`OnTime` reverification), [#53](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/53), [#52](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/52) and [#64](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/64), and the provenance of the custom Ribbon images ([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90)), were not run or recorded and are accepted as disclosed `v1.2.2` limitations. The wording that said this evidence
  was still to be reconciled is replaced; the published tag and assets are
  unchanged.

- The README and project website no longer describe `Ctrl + Shift + D` as
  opt-in: it is enabled by default, and the README shows how to turn it off
  with `M_Settings_SetEnableKeyboardShortcut False`. The footer button is named
  **Time**, not Now; normal write-back is described as writing the current
  selection, not a single cell; the regression badge and figures name the
  version or commit they were measured at, and the README says the current
  source has 32 standard suites. INSTALLATION names the `v1.2.2` Ribbon group
  `DateTime Picker`. The README lists the registry sections apart from the
  panel tabs, describes `DP_Click` as an Excel callback, completes the
  repository tree and no longer promises `v1.1.x` upgrade paths
  ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)).

- Corrected Markdown documents, issue forms and the certification template
  that disagreed with the source, tools or releases. The release procedure and
  certification template write `test-results/release-evidence.json`, which Git
  ignores, and no longer claim that `check_release.py` inspects package
  contents. The README no longer calls production-called procedures
  harness-only, scopes the WinAPI invariant to committed changes, lists the
  harness seams and settings setters, and summarizes the #113 fix. The bug
  form and checklists place the full provider-lease boundary at `v1.2.1`, ask
  for `DP_WriteResult` only where the API returns it, and describe a lease left
  after a VBA reset as expected. SECURITY names email as the working private
  channel, and the Code of Conduct credits the Contributor Covenant licence
  ([#193](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/193)).

### Validation

- Pre-certification development run at `69a94d0` on the embedded `.xlsm` with
  the branch modules re-imported: standard pack
  `State=PASS; Run=911; Passed=911; Failed=0; CleanupFailures=0` (879 plus the
  32 assertions added for [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114) and [#115](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/115)). Manual
  checks on the same host: caption on the Ribbon, right-click entry and picker
  window; right-click entry in Page Layout view; no message when closing a copy
  that never started; Reset when running and when never started. This is
  development evidence; release certification of the exact tagged commit and
  both packaged hosts will be recorded in [#122](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/122).

### Compatibility

- No supported API name, signature or default changed.

- `src/ribbon/customUI14.xml` (Office 2010 format) is replaced by
  `src/ribbon/customUI.xml` (Office 2007 format, `2006/01`), the part every
  release has actually shipped ([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90)). Nothing the Ribbon uses needs the 2010
  format. Build scripts or notes that copied `customUI14.xml` must copy
  `src/ribbon/` into the package's `customUI/` folder instead; RELEASING.md
  lists the mapping.

- Display captions only ([#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88)). Code that looked for the picker window by
  its old title `DATETIME PICKER` must use `Date / Time Picker`. Identifiers
  are unchanged: `VBA_DATETIMEPICKER` (settings and context-menu tag), the
  provider-lease names, Ribbon control ids and callbacks, and the demo
  worksheet name `DATE PICKER DEMO`. A demo sheet built by an earlier version
  keeps its old title band until it is rebuilt.

- New technically public routines `M_Ribbon_ResetShouldStart` and
  `M_Ribbon_LifecycleSucceeded` are called by `Ribbon_Reset` and are public so
  the regression harness can test them; they are not supported API. The same applies to `M_ContextMenu_EnsureForRightClick`,
  which the manager calls from `SheetBeforeRightClick`. The harness gains the
  `ContextMenuCoverage`, `ContextMenuResync`, `StopWithoutOwnership` and
  `RibbonReset` suites.

- Code that relied on `DP_Stop` showing the refusal for a copy that never
  started will no longer see it. `M_Lifecycle_Test_LastSucceeded` is still
  `False` after such a stop.

- Code that called the shortcut, right-click or grid-icon setter in a copy
  that was never started, and relied on the call registering or removing the
  shortcut, right-click entry or grid icon at once, must call `DP_Start`; the
  saved value is applied there
  ([#194](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/194)).

### Known limitations

- The `v1.2.2` manual matrices accepted as disclosed limitations in [#63](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/63) are
  not backfilled by this release.

---

## [1.2.2] - 2026-10-01

> 🩹 **Patch** · lifecycle and diagnostic stabilization release · no supported API break

**2026-10-01 post-publication correction:** the annotated `v1.2.2` tag targets
`4d5b0419154c48b580c504f69629ea64efefa6d1`, and the
[GitHub Release](https://github.com/danielep71/VBA-DATETIMEPICKER/releases/tag/v1.2.2)
publishes both assets, hashes and reported both-host regression results.
Downloaded asset hashes match the published values. The earlier wording
overstated completion. Neither publication nor matching hashes substitutes for
the certification gates. **Certification issue administratively closed 2026-10-01 (updated
annotation):** by maintainer decision, with explicitly accepted deviations. This is not a full certification under `RELEASING.md`; the following mandatory evidence remains incomplete —
the manual matrices for [#50](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/50), [#27](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/27) (full real-`OnTime` reverification), [#53](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/53), [#52](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/52) and [#64](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/64), and the provenance of the custom Ribbon images ([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90)), were not run or recorded and are accepted as disclosed `v1.2.2` limitations. See [#63](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/63).

### Added

- Added a standardized installation and maintainer release documentation set with project-specific deployment, certification, provenance, recovery, and post-publication controls.

- Added a root `VERSION` marker, now at `1.2.2`.

- Grid-icon shapes now carry a durable ownership marker in `AlternativeText`.
  The shape name selects candidates and never proves ownership. Two markers are
  recognized: the legacy `DatePicker Grid Entry Point`, and
  `DatePicker Grid Entry Point | dp-owner-v1=<provider-token>` whose token must
  match `\d{14}-\d{8}-[0-9A-F]{1,8}` exactly. Blank, malformed, unknown-schema
  and unreadable markers all fail
  closed, so an unrelated shape sharing the `DP_GridIcon` name is never moved,
  resized, rebound, re-marked or deleted — and creation refuses rather than
  promoting over it. Ownership is product-level for this release, so a legacy
  icon or one carrying another provider's token is reclaimable
  ([#53](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/53)).

- Live-clock registrations are observable and recoverable. Every scheduling call
  records the exact `EarliestTime`, `LatestTime` and `Procedure` it asked Excel
  for, and every tick is scheduled with `LatestTime = EarliestTime + 30 seconds`
  so a registration can be shown to be dead. Cancellation matches the exact
  scheduled values: the stored qualification retained from the original
  registration is what a cancellation or retry must match, while a freshly
  resolved qualification is used only for a new schedule. A cancellation that
  fails retains that registration as unresolved and refuses a restart until a
  stale callback arrives, a retry cancellation against the retained identity
  succeeds, or the retained `LatestTime` passes. Because a tick that misses its
  window is dropped rather than delayed, `M_Timer_EnsureHealthy(EntryPoint)` is
  added as the single health-only bridge, letting the form repair a dropped
  registration on reactivation without stopping the timer, reapplying the clock
  mode or touching the form; a healthy registration produces no scheduling call
  ([#27](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/27)).

### Changed

- Standardized the pull-request review contract around exact-candidate evidence, compatibility, risk and recovery, security and provenance, and project-specific validation gates.

- Standardized changelog governance and added an explicit Unreleased staging
  section without altering published release history.

- **Diagnostic address caps are now per write operation, not per target area.**
  This supersedes the `1.2.1` note recording the per-area behavior. Budgets are
  per outcome category and per operation: locked, formula-skipped and failed
  each retain up to 25 addresses across the whole operation. Structured address
  fields now contain only worksheet addresses; the truncation sentinel that
  used to appear inside them is gone, and the omitted count is reported in the
  human-readable shortfall description instead
  ([#51](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/51)).

- Shutdown and repair are transactional. Every cleanup step is attempted even
  after an earlier one fails, each outcome is recorded, and the provider lease is
  released **last**, only once critical cleanup is proven clean. A lease-bar
  deletion that cannot be verified retains the local ownership token rather than
  discarding it, so a later retry still holds the proof it needs. Startup is
  deliberately asymmetric: a fresh start that fails rolls back its own work and
  releases the lease it acquired, while a repeated start into a runtime that
  already owned the lease preserves that runtime and never releases a
  pre-existing lease. `DP_RepairRuntime` never releases the lease, and remains
  the one documented exception to preserving the caller's event state — it
  leaves `Application.EnableEvents` `True` on purpose. Force-releasing a lease
  stays an explicit operator action
  ([#50](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/50)).

- Demo fast mode is exception-safe. Entry captures all four `Application`
  properties before the first mutation and rolls back everything it applied if
  it fails partway; exit attempts every restoration independently. A demo sheet
  that was successfully constructed is now reported as a **failed operation** if
  `Application` state could not be restored, because leaving Excel with
  `EnableEvents=False`, `Calculation=Manual` or alerts suppressed outweighs a
  correct sheet ([#52](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/52)).

### Fixed

- **The Ribbon demo command now shows the demo sheet on the click that builds
  it.** It previously built the sheet visible, read that visibility back and hid
  it again, so the first click appeared to do nothing. The decision is now taken
  from the sheet's state before it is ensured: absent creates, shows and
  activates; existing and visible hides; existing and hidden shows and
  activates, with `xlSheetHidden` and `xlSheetVeryHidden` treated as one
  pre-existing state. Host resolution is unchanged from the policy recorded
  under [#23](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/23). This
  supersedes the `1.2.1` note recording the defect as deferred and unfiled
  ([#64](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/64)).

- Corrected the regression harness's error-handling model. A called routine
  cannot arm, disarm or replace its caller's handler; 42 re-arms and 34
  comments asserting otherwise were removed, and the rule is now regression-
  locked ([#32](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/32)).

### Validation

- Verified historical version ordering, comparison links, and policy links.

- Reviewed executable implementation baseline for this candidate:
  `d99fefaa8fec97348ffb990e066d42371a0cdb69`. Every behavioral entry above
  describes behavior present at that implementation commit. Subsequent
  release-line commits through the documentation reconciliation do not change
  `src/`, `test/` or `demo/`. This SHA is the implementation-review
  baseline, not the final release identity. **2026-10-01 correction:** the tag
  target is `4d5b0419154c48b580c504f69629ea64efefa6d1`; the empty executable
  diff establishes review continuity only. The exact-release certification issue was administratively closed
  in [#63](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/63) with explicitly accepted deviations; the manual matrices not run are
  listed in the post-publication note above and full certification remains incomplete.

- Reconciled the candidate documentation set against the executable source
  baseline above: `README.md`, `CHANGELOG.md`, `VERSION`, `dist/README.md`,
  `INSTALLATION.md`, `CONTRIBUTING.md`, `RELEASING.md`, the pull-request and
  issue templates, and the new `docs/RELEASE_CERTIFICATION_TEMPLATE.md`
  ([#54](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/54)). The
  project Wiki is maintained outside this repository and was reconciled
  separately against repository documentation baseline
  `029d3d4a2fd33413009852b69c2602e03602a621`. Its page-level
  `Reviewed commit` records the behavior/documentation review point, not the
  later #63 tag-target / release SHA.

- Documented the real compile dependency of the current product: `M_DatePicker`
  reaches `DP_Demo_EnsureDemoSheet` in `demo/M_DP_DEMO.bas`, which in turn calls
  `demo/M_DEMO_BUILDER.bas`, so `src/` does not compile on its own. This was
  introduced during the `v1.2.0` cycle (corrected 2026-10-01; it is absent at
  `v1.1.1`) and is recorded as current fact rather than intended architecture;
  removing it is tracked as
  [#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86) under
  [#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24). The separate
  harness dependency on `demo/M_DEMO_BUILDER.bas` remains
  [#35](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/35).

- Added `docs/RELEASE_CERTIFICATION_TEMPLATE.md`, which records certification
  evidence in a fixed shape: reviewed source SHA and tagged SHA as separate
  fields, mandatory evidence for both the embedded `.xlsm` and the packaged
  `.xlam`, verbatim runner summary lines, and the source-identity rules that
  force a rebuild, package retest and re-hash when candidate source changes after
  artifacts exist.

- Converged the release branch with the standardized repository baseline from
  `main` ([#75](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/75)).

- Clarified the `1.2.1` error-preservation contract recorded under
  [#48](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/48). The
  original error **number** and **causal description** are preserved when a
  failure is re-raised; `Err.Source` is deliberately re-contextualized to name
  the raising procedure and the step it failed in. The published wording
  describing capture of number, source and description and re-raising "the
  original" is too easily read as source preservation, and is superseded by this
  note rather than rewritten.

- Corrected the `1.1.1` classification of
  [#5](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/5). It was filed
  under *Verified — no action required*, but was closed as completed with
  targeted wiki notices. The `1.1.1` entry now lists it with the fixed findings,
  attributes the notices to it, and carries a dated correction note. Two counts
  in the same entry were also corrected: the `ApplicationState` suite has eleven
  assertions, not nine, and the wiki had 23 files, not 21.

- Corrected the `1.2.1` description of
  [#47](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/47) coverage.
  The injected fault is consumed in `UserForm_Initialize`; `UserForm_Activate`
  is verified by source inspection, not by a second injected fault. The
  published `1.2.1` entry describing injected coverage of both is superseded by
  this note rather than rewritten.

### Compatibility

- **`M_Picker_EnsureManager` is parameterless again.** The optional
  `ByRef EventsDisabledByCaller As Boolean` output parameter added in `1.1.1`
  is removed, so the routine is once more an Excel macro entry point reachable
  from Alt+F8 and assigned controls. Behavior is unchanged: it still preserves
  the caller's `Application.EnableEvents` state, but no longer reports it.
  A VBA caller that passed the argument no longer compiles; read
  `Not Application.EnableEvents` before the call instead. The routine is an
  advanced maintenance helper rather than supported API, and its exposure is
  classified under
  [#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25).

- No other technically public signature changed since `1.2.1`. Public
  additions are `M_Timer_EnsureHealthy` (see Added), the
  `M_DemoSheet_ResolveShowOnToggle` decision helper, and internal test seams
  (`M_Lifecycle_Test_*`, `M_Timer_Test_*`, `DEMO_FastMode_Test_ArmFault`,
  `DEMO_FastMode_ResolveFailure`). These are not supported API and may change
  without notice; their classification is
  [#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25).

---

## [1.2.1] - 2026-08-26

> 🩹 **Patch** · integrity hotfix correcting safety-contract gaps shipped in `v1.2.0`

### 🧭 Release intent

`v1.2.1` corrects defects in behavior `v1.2.0` already claimed. It contains no
refactor and no new features. Corrections are published against the released
`v1.2.0` notes rather than by rewriting them.

### 🐛 Fixed

- **Provider lease admission is now enforced on every runtime entry path**
  ([#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37)).
  At `v1.2.0` only `DP_Start` consulted the provider lease. `DP_Show` and
  `DP_Preload` reached `M_Picker_EnsureManager` without proving ownership, and
  `DP_Click`, `DP_OpenForActiveCell`, the keyboard path and `Ribbon_ShowPicker`
  all funnelled into that same unguarded path. A refused second copy could
  therefore create a manager, load settings, hook Application events, register
  `Application.OnKey`, load a form, and later remove the true owner's
  registrations during its own teardown.

  Admission is now a single acquire-or-verify gate applied at the lowest shared
  boundary each path reaches. It is idempotent for the current owner, fails
  closed for a foreign or unverifiable lease, and mutates no shared state on the
  refusal path. `M_Picker_EnsureManager` additionally fails closed, so direct
  calls to that technically public bootstrapper cannot bypass admission.

- **A disabled keyboard shortcut is honored by the settings-panel save path**
  ([#42](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/42)).
  `UF_SettingsPanel_Save` forced the shortcut back on whenever right-click and
  the grid icon were both disabled, then persisted that value and registered it
  through `Application.OnKey`. A user who had deliberately disabled all three
  built-in entry paths could not keep that configuration.

  The equivalent block had already been removed from
  `M_Settings_SetShowRightClick` and `M_Settings_SetShowGridIcon`, which is why
  all three module setters still carried an empty `PROTECT MANUAL ACCESS PATH`
  banner. The UserForm copy was missed, so setter-level coverage passed while
  the real panel still overrode the user's choice. The save path now resolves
  through a single pure seam that returns the current setting unchanged.

- **A write never reports partial mutation as an exception carrying no result**
  ([#21](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/21)).
  `M_WriteBack_PopulateRange` raised on both a zero-write area and an unexpected
  technical error, and both raises sat before the accumulation block. An area
  that raised discarded its own classification counts, and because the raise
  escaped the area loop it took every area already accumulated with it. A
  writable area followed by a failing one mutated the workbook and then returned
  no `DP_WriteResult` at all, and the totals depended on the order Excel
  enumerated `Target.Areas`.

  A zero-write area is now an outcome rather than an exception, so totals are
  complete and order-independent. An unexpected technical error is now decided by
  one rule: whether any cell, in this area or an earlier one, has produced an
  outcome. If none has, the original error is raised with its identity preserved,
  because nothing is destroyed by raising and a programming error reaching the
  engine must stay loud. If one has, the error is recorded in the result and the
  facts observed so far are returned.

  Population stops at the first technical failure rather than continuing to
  mutate the workbook, so the areas it stopped short of are absent from
  `AttemptedCount`. A technical-failure result is therefore **bounded** —
  `Written + Locked + Formula + Failed <= Attempted` — rather than balanced, and
  because the counts alone can then look complete, the failure is reported
  separately rather than inferred from them.

- **An unrecoverable window-style failure no longer presents the form**
  ([#47](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/47)).
  Both call sites of `M_Window_RemoveTitleBar` discarded its return value, so a
  `DP_WindowStyleResult` reporting `RecoveryRequired` was dropped in silence and
  the picker went on to show with a window style that had been partly applied
  and could not be rolled back.

  Both sites now consume the result. `UserForm_Initialize` records the failed
  step and the last API error and then fails the load, which is the only
  available action for an instance still under construction.
  `UserForm_Activate` records the same diagnostics, marks itself activated
  before anything else so the unload cannot re-enter the path, and unloads the
  form.

- **A handler that cleans up before re-raising now reports the error that
  actually occurred**
  ([#48](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/48)).
  Every `On Error` statement resets the `Err` object, and so does `Err.Clear`.
  Two handlers cleaned up and then raised from the live `Err` object, so the
  caller received error `0` with a blank description instead of the cause.

  `DP_FillTableColumn` restored `gDP_WriteValue` under `On Error Resume Next` and
  cleared `Err` before raising. The loss was conditional on the pending write
  value having been staged, which is true for every failure inside the fill
  itself. `UF_SettingsCheckBoxFont_Create` released its temporary font object
  under `On Error Resume Next` and then restored handling with `On Error GoTo 0`.
  It never called `Err.Clear` and did not need to, so its loss was unconditional.

  Both now capture number, source and description at handler entry before
  anything touches `On Error`, run cleanup separately, capture any cleanup
  failure separately, and re-raise the original with cleanup diagnostics appended
  when useful.

  All production source was audited mechanically: 243 `Err.Clear` sites, 87
  `Err.Raise` statements reading the live `Err` object, and exactly two where
  clearing precedes the raise — the two above. After the fix the same audit
  reports 85 live-`Err` raises and no defect, so no further occurrence exists.

### 🔧 Changed

- A refused provider now reports once per user action rather than once per
  delegating layer. `DP_Preload` refuses silently, because a background startup
  optimization must not raise a second message box after `DP_Start` has already
  reported.

- A write operation that writes no cell now returns a complete `DP_WriteResult`
  with `WrittenCount = 0` instead of raising. Callers report it through
  `M_WriteBack_ReportShortfall` as a normal shortfall message. Single-area
  writes are unaffected.

- `M_Picker_SelectDate` and `DP_Now` store the selected date only when at least
  one cell received it. A zero-write previously raised out of the engine and
  never reached those assignments, so this preserves the prior contract now
  that a zero-write returns normally.

- A window-style failure reported as `RecoveryRequired` is now terminal for that
  form load. The picker fails rather than presenting a window whose style is
  neither fully applied nor rolled back. A subsequent load is unaffected.

- `DP_WriteResult` gains `TechnicalFailureOccurred`, `TechnicalFailureStep`,
  `TechnicalFailureNumber` and `TechnicalFailureDescription`. The addition is
  backward compatible: existing field names, types and meanings are unchanged.
  Adding members to a public result type would ordinarily require a minor bump
  under the versioning policy stated at the top of this file. It is carried in a
  patch because the fields are the reporting mechanism for the #21 correction —
  a bounded result cannot be described without them — and because no supported
  member is added, removed, renamed or redefined. Recorded as a deliberate
  deviation rather than left to inference.

- `M_WriteBack_ReportShortfall` no longer stays silent when `WrittenCount`
  reaches `AttemptedCount` if a technical failure is flagged, and
  `M_WriteBack_DescribeShortfall` names the step the operation stopped at. The
  areas an aborted operation never reached are not counted, so the counts alone
  could otherwise describe a smaller operation than the user asked for.

### 📖 Documentation

- **The Wiki no longer teaches a shutdown that bypasses ownership**
  ([#17](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/17)).
  `Workbook-Lifecycle` recommended an explicit `BeforeClose` teardown that set
  `gDP_Manager = Nothing` and then called `M_ContextMenu_Remove`,
  `M_KeyboardShortcut_Remove`, `M_Timer_Stop`, `DP_Close` and
  `M_GridIcon_PurgeAll` directly. It never called `DP_Stop` and never released the
  provider lease.

  An owner that ran the recipe stranded ownership for the rest of the Excel
  process. A refused second copy that ran it removed the true owner's shortcut,
  menu entry and icons: `DP_Stop` and `DP_RepairRuntime` refuse a caller that
  cannot prove ownership, but the low-level helpers do not check, because they are
  the internals those APIs call once admission is already proven. The published
  recipe therefore bypassed the protection the one-provider lease exists to give.

  `BeforeClose` now calls `DP_Stop`. The old recipe is explained in place rather
  than deleted, so the record of what was published stands, and the low-level
  helpers are now identified as internal and diagnostic rather than substitutes
  for the ownership-aware lifecycle API.

- `Public-API` omitted `FailedCount` and `FailedAddresses` from the
  `DP_WriteResult` listing while the accounting invariant printed beneath it
  referred to `FailedCount`. Both fields existed in the source throughout; only
  the page was incomplete. They are restored, the four `TechnicalFailure` fields
  are documented, and the invariant is stated as holding for a result that
  completed, with the bounded technical-failure case described separately.

- `Public-API` address-cap wording now matches the code. The 25-address cap is
  applied per target area rather than per operation, so a discontiguous write can
  report more than 25 addresses in a category while the classification totals stay
  exact. Moving to one cap per operation is deferred to `v1.2.2` and is not yet filed as
  an issue.

- `Installation-and-Import` showed a repository tree containing a tracked
  `demo/DatePicker Demo.xlsm`. No demo workbook is tracked: `demo/` holds the VBA
  source that builds it and the built file is a Release asset, as the root
  `README` already states. The tree now matches the repository, including `test/`,
  `dist/` and `images/`, and no longer implies the Wiki is a folder inside it.

- `Testing-and-Demo-Guide` moves from 16 suites and `Run=302` to 24 standard
  suites and `Run=431`, and lists the six suites added by this patch against their
  issues. The 16 was already stale when published: the runner ran 18 standard
  suites at `v1.2.0`.

- Wiki claims about lease refusal and the keyboard shortcut needed no rewrite.
  They were published as `v1.2.0` behavior, were false against `v1.2.0` code, and
  are true against this patch. They are corrected here rather than on those pages,
  so released history is not rewritten.

### 🧪 Validation

- Standard regression, run on both the embedded `.xlsm` and the packaged
  `.xlam`: `State=PASS; Run=431; Passed=431; Failed=0; CleanupFailures=0`
- With UI smoke: `State=PASS; Run=434; Passed=434; Failed=0; CleanupFailures=0`
- New `RuntimeAdmission` suite — 28 assertions driving every public entry path
  under both a foreign and an owned lease.
- New `SettingsSaveResolution` suite — 12 assertions driving the seam the real
  save handler executes, sweeping all eight input combinations.
- New `MultiAreaWriteResult` suite — 35 assertions driving the real public write
  path with a two-area `Union`, repeating every scenario with the areas swapped.
- New `WindowRecovery` suite — 8 assertions driving the real form through an
  injected fault at `SetWindowPos` and at the rollback step, covering both the
  initialize and activate paths and confirming that the next load succeeds.
- New `WriteTechnicalFailure` suite — 35 assertions driving the real public write
  path with a fault armed after cells were written inside one area, on entering a
  later area after an earlier one completed, and before anything had been
  observed at all. One scenario uses an earlier area that only skipped a formula
  cell, which mutated nothing but still holds an outcome that must survive.
- New `ErrorPreservation` suite — 11 assertions driving the real public
  `DP_FillTableColumn` against a real Excel Table with a write fault armed,
  asserting the caller receives the original error rather than error `0`, that
  the description names both the failing operation and the original cause, and
  that cleanup still ran.
- Baseline 302 + 28 + 12 + 35 + 8 + 35 + 11 = 431 standard; 24 standard suites,
  25 registered including UI smoke.
- Certified at `7d55cc7`, tag `v1.2.1`. Three earlier candidates — `ab15c92`,
  `359d2ca`, `128a84f` — were voided during certification. All four defects found
  were in the regression apparatus, not the component: `git diff ab15c92 7d55cc7
  -- src/` is empty, so the certified source is byte-identical to the first
  candidate. One of those defects meant the regression pack had never been
  runnable inside a packaged `.xlam` at all, so the packaged figures above are
  the first this project has gathered from the artifact it ships. That narrows,
  but does not close, the packaging boundary recorded for `v1.2.0`
  ([#16](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/16)).
- Certification ran on a developer workstation with other add-ins loaded in the
  same Excel process, not on a clean VM.
- Manual two-provider refusal matrix passed for `.xlam + embedded` and
  `embedded + embedded` in a single Excel process, including a reversal check
  confirming ownership follows start order rather than packaging.

### 🔗 Compatibility

- No supported API name, signature or default changed.
- Provider-admission behavior change is limited to paths that were already
  specified as refusing; a single participating provider sees no difference
  there. The #21, #42 and #47 corrections do change what a single provider
  observes: a zero-write returns a complete `DP_WriteResult` instead of raising,
  a `RecoveryRequired` window-style failure fails the form load instead of
  presenting it, and saving the settings panel no longer re-enables
  `Ctrl + Shift + D`. In each case the new behavior is what `v1.2.0` already
  specified.
- `M_Lease_Test_SilenceRefusalReport` and `M_Lease_Test_RefusalReportCount` are
  internal test infrastructure, not supported API. They exist because
  `Application.DisplayAlerts` does not suppress `VBA.MsgBox`, so automated
  coverage of the real entry paths would otherwise block on a modal dialog.
  Both are to be classified `internal` under
  [#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25).
- `M_Settings_ResolveKeyboardShortcutOnSave` is the settings-save resolution
  seam. It is internal implementation surface, not supported API, and is also to
  be classified `internal` under
  [#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25).
- `M_WriteBack_Test_SetFaultInjection` is internal test infrastructure, not
  supported API, and is also to be classified `internal` under
  [#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25). It exists
  because the path it covers cannot be produced on demand:
  `M_WriteBack_TryWriteCell` classifies every per-cell failure it can observe and
  raises nothing, so a genuine technical error inside the area loop is precisely
  what a test has no way to arrange. Injection is one-shot, disarms itself as it
  fires, and persists nothing.

- `#48` is delivered with two stated limitations rather than silent ticks.
  Cleanup failure is not injected by regression: the cleanup steps in both
  handlers are a `Date` assignment and an object release, neither of which can be
  made to fail without a seam for a failure mode that does not exist. The
  capture-and-append structure is implemented and uniform with
  `M_WriteBack_Apply`, but the append branch is defensive.
  `UF_SettingsCheckBoxFont_Create` has no direct regression because it is
  `Private` to the form and reached only from the settings-panel build path; its
  correction rests on review and on the mechanical audit.

### ⚠️ Known limitations

- Simultaneous active providers remain unsupported. This release closes
  admission bypasses under the exclusive-provider model; true coexistence
  remains [#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14).
- Automatic reclamation of a stale lease is still deliberately absent. Recovery
  after a VBA project reset remains the explicit
  `DP_ForceReleaseProviderLease` call.
- A pre-existing `Ribbon_Demo` demo-sheet toggle defect is not fixed here: the
  callback builds the demo sheet visible, then reads it as already visible and
  hides it. It predates `v1.2.0`, is out of scope for an integrity hotfix, and is
  deferred to `v1.2.2`. It is not yet filed as an issue.

---

## [1.2.0] - 2026-08-25

> ✨ **Minor** · safety, observability and runtime-ownership release

> 📌 **Corrected by [1.2.1](#121---2026-08-26).** This entry is preserved as
> published. Five contracts recorded below were specified but not fully
> delivered in `v1.2.0`, and were corrected in the `v1.2.1` integrity hotfix:
> provider refusal was enforced only at `DP_Start` ([#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37)); the
> settings-panel save path still forced the keyboard shortcut back on
> ([#42](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/42)); the accounting invariant holds only for a result that
> completed ([#21](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/21)); `DP_WindowStyleResult` was produced but
> discarded at both call sites ([#47](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/47)); and four Wiki pages from
> the rewrite were wrong or stale ([#17](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/17)). Read this entry
> together with `v1.2.1`.

### 🧭 Release intent

`v1.2.0` makes four contracts explicit:

1. **what the DatePicker writes** — safe selected-cell defaults, explicit broad
   Table scope and formula preservation;
2. **what it owns** — one participating current-version provider per Excel
   process;
3. **what happened** — structured worksheet/native outcomes and a harness whose
   `PASS` includes clean start, completion and cleanup;
4. **what the repository proves** — source, package validation and release
   provenance are kept as distinct claims.

This entry records the **final release state**. Detailed rationale, implementation
history, exact commits and closure evidence remain in the linked GitHub issues.

#### At a glance

| Area | Final v1.2.0 outcome | Issue |
|---|---|---|
| Table scope | Normal write-back is selected/resolved-cell; Table-column fill is explicit | [#13](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/13) |
| Wiki | Full v1.2.0 rewrite with page-level source baseline | [#17](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/17) |
| Harness errors | Real escaping error number/description preserved | [#18](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/18) |
| Harness verdict | Five states; dirty start and cleanup affect `PASS` | [#19](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/19) |
| Native styling | Transactional result, rollback and `RecoveryRequired` | [#20](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/20) |
| Write observability | `DP_WriteResult`, counts and bounded addresses | [#21](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/21) |
| Formula safety | Preserve by default; explicit override | [#22](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/22) |
| Demo | Source-built and add-in-safe | [#23](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/23) |
| Settings | Optional stable persistence namespace | [#26](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/26) |
| Provider ownership | Second v1.2.0 provider refused safely | [#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37) |
| README drift | API/event/write-scope text reconciled | [#41](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/41) |
| Keyboard | Shortcut follows explicit configuration only | [#42](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/42) |
| Grid icon | Stale Shape references detected and cleared | [#44](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/44) |
| Harness setup | Partial-success `Worksheets.Add` handled transactionally | [#45](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/45) |

Repository findings [#33](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/33),
[#34](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/34) and
[#38](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/38) were
consolidated into their owning provenance/workflow follow-up work. The automated
traffic alert [#39](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/39)
was classified as operational analytics rather than DatePicker remediation.

---

### ➕ Added

- **`DP_FillTableColumn`** — explicit supported whole-Table-data-column write:

  ```vb
  Public Function DP_FillTableColumn( _
      ByVal ValueToWrite As Date, _
      Optional ByVal ConfirmFill As Boolean = True, _
      Optional ByVal OverwriteFormulas As Boolean = False) As DP_WriteResult
  ```

  Confirmation describes the resolved Table/column scope before mutation, and
  the applied target is checked against predicted `AttemptedCount`.
  ([#13](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/13),
  [#21](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/21),
  [#22](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/22))

- **`DP_WriteResult`** — one structured write outcome covering attempted,
  written, locked-skipped, formula-skipped and failed cells; worksheet-qualified
  addresses; resolved target/Table metadata; area count; and caller event state.

  Final accounting invariant:

  ```text
  AttemptedCount =
      WrittenCount +
      LockedSkippedCount +
      FormulaSkippedCount +
      FailedCount
  ```

  ([#21](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/21),
  [#22](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/22))

- **`DP_WindowStyleResult`** — structured native-window outcome with
  `Attempted`, `Applied`, `Committed`, `RolledBack`, `RecoveryRequired`,
  `FailedStep` and `LastApiError`.
  ([#20](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/20))

- **Settings namespaces** — `M_Settings_SetNamespace` /
  `M_Settings_GetNamespace` isolate persistent preferences while retaining
  `VBA_DATETIMEPICKER` as the backward-compatible default. Namespace selection
  must happen before settings load; no automatic migration occurs.
  ([#26](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/26))

- **One-provider lease** — a temporary process-visible CommandBar lease is
  acquired before shared registrations. A second participating `v1.2.0`
  provider is refused; `DP_Stop` and `DP_RepairRuntime` are ownership-guarded.
  `DP_ForceReleaseProviderLease` is explicit operator-only recovery.
  ([#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37))

- **Source-built demo and stronger harness tooling** — the demo is generated from
  `M_DEMO_BUILDER.bas` / `M_DP_DEMO.bas`; the harness adds clean-start
  preflight, setup/environment diagnostics, self-checks and final-state
  verification. Its verdict states are `PASS`, `FAIL`, `FAIL_CLEANUP`,
  `FAIL_DIRTY_START` and `INCOMPLETE_SKIPPED`.
  ([#18](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/18),
  [#19](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/19),
  [#23](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/23))

---

### 🔧 Changed

- **Table writes are safe by default.** Calendar selection, `DP_Today` and
  `DP_Now` no longer infer a whole Table data-column write from one selected
  Table cell. Use `DP_FillTableColumn` when broad scope is intended.
  ([#13](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/13))

- **Formulas are preserved by default.** Ordinary and date-returning formulas
  are reported as formula skips; ordinary formulas can be replaced only through
  an explicit `OverwriteFormulas:=True` call where supported. Array formulas
  remain non-overridable write failures.
  ([#22](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/22))

- **Keyboard access is explicit.** `Ctrl + Shift + D` is no longer forced on
  when right-click and the grid icon are disabled. Zero built-in interactive
  access paths is a valid configuration. Removal restores Excel default handling,
  not an unobservable third-party predecessor.
  ([#42](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/42))

- **Borderless styling is transactional.** A post-commit native failure attempts
  rollback; rollback failure produces `RecoveryRequired=True` without replacing
  the original failure diagnostic.
  ([#20](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/20))

- **Distribution is source-first.** Generated `.xlam` and demo `.xlsm` files are
  release assets; committed VBA/Ribbon/UserForm/demo/test source remains the
  reviewable source of truth.
  ([#23](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/23))

---

### 🐛 Fixed

- **Write-back integrity:** fixed silent/non-raising Excel write outcomes around
  array formulas, incorrect bulk-path written counts, and per-area shortfall
  dialogs. `WrittenCount` now represents observed logical writes and one
  interactive operation produces one shortfall summary.
  ([#21](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/21))

- **Formula destruction:** both bulk and per-cell paths now enforce the same
  default preservation policy.
  ([#22](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/22))

- **Harness error evidence:** suite handlers no longer erase the original error
  before recording it.
  ([#18](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/18))

- **Harness run integrity:** cleanup failures, incomplete suites and dirty
  predecessor state can no longer result in `PASS`; final observable state is
  verified after teardown where Excel exposes it.
  ([#19](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/19))

- **Scratch-sheet setup:** an observed `Worksheets.Add` partial-success condition
  is recovered only when one new worksheet can be identified and validated.
  Zero candidates fail; multiple candidates are ambiguous and none is deleted.
  No blind retry is performed.
  ([#45](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/45))

- **Settings isolation/cleanup:** deployments can opt into independent persistence,
  and regression namespace cleanup no longer leaves empty test application keys.
  ([#26](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/26))

- **Grid-icon lifecycle:** stale retained `Shape` references no longer raise
  teardown noise or suppress future icon creation; stale state is detected and
  cleared before use.
  ([#44](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/44))

- **Documentation/source drift:** README statements and the full Wiki were
  reconciled with the final v1.2.0 API and behavior.
  ([#17](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/17),
  [#41](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/41))

---

### 📖 Documentation

- Rebuilt `README.md` as the current technical landing page.
- Added `INSTALLATION.md` for source/add-in deployment, upgrade and recovery.
- Rebuilt `CONTRIBUTING.md` around v1.2.0 engineering contracts.
- Expanded `SECURITY.md` and `CODE_OF_CONDUCT.md` around trust boundaries and
  evidence-led collaboration.
- Rebuilt the pull-request, bug-report and feature-request templates around
  write scope, formulas, provider ownership, namespaces, native outcomes and
  harness evidence.
- Hardened `.gitignore` for the source-first repository policy.
- Completed the Wiki rewrite against source baseline:

  ```text
  6435c9170f1707a6269f2e307d158a0faf0cae21
  ```

  All 21 substantive pages carry:

  ```text
  Applies to:      v1.2.0
  Reviewed commit: 6435c91
  ```

  ([#17](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/17))

---

### 🧪 Validation

Final recorded standard source regression:

```text
State=PASS; Run=302; Passed=302; Failed=0; CleanupFailures=0
```

Additional recorded evidence includes formula/literal/array-formula write
classification, independent native-window state verification, settings namespace
isolation/cleanup, and a real two-project `v1.2.0` provider matrix covering
refusal, refused teardown/repair, ownership transfer, stale-lease failure,
Excel-restart recovery, WinAPI-disabled operation and clean release.
([#20](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/20),
[#22](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/22),
[#26](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/26),
[#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37))

The final packaged `v1.2.0` `.xlam` remains a **release-certification boundary**:
source regression does not by itself establish package-specific smoke or exact
source↔asset provenance.

---

### 🔗 Compatibility

`v1.2.0` is a **minor release**.

- No existing documented supported consumer member is removed or renamed.
- New supported capabilities/types include:

  ```text
  DP_FillTableColumn
  DP_WriteResult
  DP_WindowStyleResult
  M_Settings_SetNamespace
  M_Settings_GetNamespace
  DP_ForceReleaseProviderLease
  ```

- **Table scope:** existing code relying on omitted/default arguments to fill a
  whole Table column must move to explicit `DP_FillTableColumn` or an intentional
  internal broad-scope call.

- **Formulas:** code intentionally replacing ordinary formulas must explicitly
  opt in to formula overwrite on a supported write path.

- **Keyboard:** code relying on the shortcut re-enabling itself must now enable it
  explicitly.

- **Providers:** only one participating current-version provider may own an Excel
  process. A second is refused and cannot tear down/repair the owner.

- **Settings:** installations that configure no namespace keep the exact legacy
  persistence location/meaning. Isolation is opt-in and must be selected before
  settings load.

- **Partial writes:** skipped/failed cells are now observable through
  `DP_WriteResult`; interactive reporting is consolidated once per operation.

- **Harness consumers:** parse the named `State=...` verdict and fields rather
  than treating assertion totals alone as certification.

Technically `Public` callbacks/test seams and undocumented `M_...` helpers are not
automatically part of the supported consumer contract; code calling them directly
should be reviewed when upgrading.

---

### ⚠️ Known limitations

- **True multi-provider coexistence is not implemented.** v1.2.0 provides one
  owner plus refusal, not arbitration.
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14))

- **Mixed-version sessions are unprotected.** A pre-v1.2.0 provider does not
  participate in the lease protocol.

- **`Application.OnKey` predecessor state is unobservable.** Teardown restores
  Excel default handling, not an unknown displaced macro.

- **Default settings are still Windows-user-global** unless a stable namespace is
  configured before settings load.

- **Exact source↔release-asset provenance is not yet guaranteed.**
  ([#16](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/16))

- **Automated software-quality / release certification is still incomplete.**
  Traffic analytics is operational telemetry, not DatePicker CI.
  ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15))

- **The technically `Public` surface remains larger than the supported API.**
  Formal supported/callback/internal classification remains follow-up work.
  ([#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25))

- **Accessibility, high-DPI and high-contrast behavior is not fully certified**
  across Office/display configurations.
  ([#29](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/29))

---
## [1.1.1] - 2026-08-22

> 🩹 **Patch** · correctness and disclosure release · public API unchanged

### 🧭 Release intent

A corrective release following an internal code and repository assessment of
`v1.1.0`.

The defects fixed here share a shape. A bootstrapper that re-enabled Excel
events a caller had deliberately suppressed; two copies of a window lookup that
had quietly diverged; five WinAPI call sites reading an error slot through a
path the language does not guarantee. Each one worked in the common case and
failed in the case nobody had reached yet, and none of them announced anything.

One defect the assessment reported did **not** reproduce and was closed on
evidence rather than remediation. A second reproduced only in narrowed form and
was remediated at that scope. Two more were found while fixing the ones that
did.

The two most serious findings — the table write-scope default and the absence of
a runtime ownership model — are **not** fixed here. They need design work that
does not belong in a patch. This release documents both instead, in the README
and below, so that shipping with them open is a stated decision rather than an
omission.

#### At a glance

| Issue | What it was |
|:--:|---|
| [#2](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/2) | 🔴 `M_Picker_EnsureManager` re-enabled Excel events underneath the caller |
| [#3](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/3) | 🟠 Two caption-based window lookups had diverged |
| [#4](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/4) | 🟡 WinAPI error capture did not use `Err.LastDllError` |
| [#5](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/5) | 🔴 Wiki obsolescence claim narrowed on verification; the real `v1.1.1` deltas received targeted notices |
| [#6](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/6) | 🟡 README named files that do not exist |
| [#7](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/7) | 🟡 README claims exceeded what the release demonstrates |
| [#8](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/8) | 🟠 Governance documents contradicted the tracked binary policy |
| [#11](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/11) | 🟡 Traffic workflow used a movable action tag and an unscoped token |
| [#1](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/1) | ✅ Did not reproduce — `.gitattributes` adoption was already complete |

🔴 P1 · 🟠 P2 · 🟡 P3 · ✅ verified, no action required.

> **Correction (2026-10-01):** this entry originally filed
> [#5](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/5) under
> *Verified — no action required*. #5 was closed as completed: its broad claim
> did not reproduce, but it delivered the targeted wiki notices recorded under
> Documentation. The classification was corrected; no shipped behavior changed.

---

### 🐛 Fixed

- Fixed `M_Picker_EnsureManager` forcing `Application.EnableEvents = True` on
  every call. `DP_Start`, `DP_Show` and `DP_Preload` all route through it, so a
  business macro that had deliberately suppressed events had them re-enabled
  underneath it — silently, mid-transaction. The bootstrapper now observes the
  caller's state and reports it through a new optional
  `ByRef EventsDisabledByCaller As Boolean` output, and `DP_RepairRuntime` is
  the only routine in the component that writes to `Application.EnableEvents`.

  A manager hooked while events are disabled is a valid, self-correcting state:
  the `WithEvents` reference stays live and Excel resumes dispatching as soon as
  the caller restores events. `Is_Hooked` derives from the manager's own hook
  flag and its stored `Application` reference and does not consult
  `EnableEvents`, so a suppressed-event session does not cause repeated manager
  recreation. ([#2](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/2))

- Fixed `M_Window_BeginUserFormDrag` resolving its own window handle instead of
  calling `M_Window_GetUserFormHwnd`. Two copies of the same `FindWindow`
  fallback existed, and they had already diverged — the resolver exits early on
  a blank caption, the drag path did not and would call `FindWindow` with an
  empty string. The drag path now delegates, `FindWindow` call sites drop from
  four to two, and the caption policy and blank-caption guard apply to every
  WinAPI-dependent routine.
  ([#3](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/3))

- Fixed WinAPI error capture calling `GetLastError` directly at five sites. VBA
  populates `Err.LastDllError` from the same thread-local slot and guarantees it
  is read against the failing `Declare`d call; reaching the slot through another
  declared call does not carry that guarantee. All five converted, both
  `GetLastError` declarations removed from the `VBA7` and pre-`VBA7` branches,
  and the four `SetLastError 0` pre-clears preserved — they are what makes a
  zero return distinguishable from a genuine failure where the API's return
  value is ambiguous.
  ([#4](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/4))

- Fixed the traffic export workflow reporting success while failing. The step
  that opens an alert issue passed `check=False` to both its `gh` invocations
  and never inspected the return code, so a denied API call was discarded and
  the job exited zero. Both now capture stderr, emit `::error::` and exit
  non-zero. The duplicate-alert probe was the more dangerous of the two: a
  failure read as "no existing alert", which would have created a duplicate
  issue every day once the permission was restored.
  ([#11](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/11))

- Fixed the README naming files that do not exist. The repository structure and
  installation steps referenced `src/ribbon/customUI.xml` and
  `demo/DatePicker Demo.xlsm`; the tracked files are `customUI14.xml` and
  `DATEPICKER.xlsm`.
  ([#6](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/6))

- Fixed `CONTRIBUTING.md` and the pull request template asserting that the
  repository stores exported source "not a binary workbook" while
  `demo/DATEPICKER.xlsm` is tracked and `.gitignore` excludes only
  `/dist/*.xlam`. Both now carry a table distinguishing the tracked demo
  workbook, the untracked add-in, and `UF_DatePicker.frx` — which is form source
  rather than a build artifact and was covered by neither policy.
  ([#8](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/8))

### ➕ Added

- Added `TST_DP_RunSuite_ApplicationState` to the regression harness, wired into
  both `TST_DP_RunAllInternal` and the `TST_DP_RunSuiteSafe` dispatcher so it
  runs unconditionally rather than behind the UI-smoke flag. Eleven assertions:
  bootstrap, `DP_Start`, `DP_Show` and `DP_Preload` each preserve a disabled
  event state; `EventsDisabledByCaller` reports it; the manager still hooks and
  `Is_Hooked` stays `True` while events are suppressed; write-back writes the
  target cell with events disabled and restores both the disabled and the
  enabled case; and `DP_RepairRuntime` still force-enables.

- Added a **Known limitations** section to `README.md` covering the two P1
  defects that ship open in this release, and the operating conditions under
  which the component is supported.

- Added a **Repository automation credentials** section to `SECURITY.md`: the
  control table for `TRAFFIC_TOKEN`, a 90-day rotation rule with its triggers,
  the rationale for isolating an `Administration: read` token, and what the
  public `traffic-history` branch does and does not contain.

### 🔧 Changed

- `TST_DP_RunSuite_LifecyclePair` asserted that `Application.EnableEvents` is
  `True` after `DP_Start`. That test encoded the defect and only ever passed
  because the bootstrapper forced events on. It now captures the caller's state
  before `DP_Start` and asserts it is unchanged. Its failure on the first run
  after the fix was the confirmation that the fix worked.

- The traffic export workflow is scoped and pinned. `actions/checkout` is pinned
  to the full commit SHA that `@v6` resolved to, so a moved tag cannot change
  what runs; `TRAFFIC_TOKEN` moved to a dedicated `analytics` environment and
  was removed from repository scope; and `traffic-history` is protected against
  deletion and force-push. The token was regenerated during this work — it had
  already expired, so the export had been failing before this release began.
  ([#11](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/11))

- `README.md` claims now match what the release demonstrates. The headline read
  as though no add-in exists while the repository distributes one;
  "Enterprise-friendly" was replaced with "Manager-driven" and
  "Deployment-friendly", neither of which asserts anything untested; and the
  table-column feature bullet carries an explicit warning about its blast
  radius. The Roadmap section was removed — milestones are public and current, a
  hand-maintained list is neither.
  ([#7](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/7))

### 📖 Documentation

- `CONTRIBUTING.md` and the pull request template were rewritten. Beyond the
  binary-policy correction, they now carry what this release established:
  `Application.EnableEvents` is caller-owned; write scope requires explicit
  intent; `M_Window_GetUserFormHwnd` is the single handle resolver and
  `WS_CAPTION` is manipulated in exactly one routine; `Err` must be captured
  before any `On Error` statement; and the harness recovery procedure for an
  aborted run.

  The template gained the three sections it lacked — application state, write
  scope, and a validation environment record.

- The wiki carries a notice on `Home`, `Public-API` and `Manager-and-Events`
  covering the `EnableEvents` change and the corrected file paths. A full
  rewrite against `v1.1.1` is deferred; until it lands, `README.md` and the
  tagged source are authoritative where they disagree.
  ([#5](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/5); full rewrite
  [#17](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/17))

  The finding behind these notices was narrowed on verification. The report
  described every page as documenting a superseded architecture, and named five
  specific contradictions. None reproduced: the pages list the current component
  names, reference no BMP payload, call the current startup procedures including
  the `v1.1.0` additions `DP_Preload` and `DP_Hide`, document
  `Application.OnTime` rather than `SetTimer`, and match the three callbacks in
  `customUI14.xml`. The wiki is 23 files, not the eight reported, and
  `UPDATE_NOTES` records it as updated *for* `v1.1.0`. The defects that did
  exist were the `EnableEvents` description and the file-path drift above, so
  the proposed archive of the whole wiki was withdrawn.

### ✅ Verified — no action required

Two reported claims did not reproduce. Both are recorded rather than dropped: a
release that silently omits findings which turned out to be wrong is less
trustworthy than one that says what was checked.

- **`.gitattributes` adoption was already complete.** The report described it as
  incomplete and recommended a renormalization commit.
  `git add --renormalize .` reported a clean tree, `git ls-files --eol` showed
  every tracked text file stored LF in the index, and `git check-attr` confirmed
  `UF_DatePicker.frx` resolves to `binary` / `merge: binary` and is excluded from
  normalization — which it must be, since a normalized `.frx` corrupts the form.
  ([#1](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/1))

- **The governance documents referenced wiki pages that all exist.** The report
  listed `Public-API`, `Installation-and-Import`, `UserForm-UI-Layer`,
  `Release-Checklist` and `UPDATE_NOTES` as nonexistent. All five are present.
  ([#8](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/8))

### 🧪 Validation

Validated manually in desktop Microsoft Excel for Windows.

```text
Debug → Compile VBAProject               clean
TST_DP_RunAll                            150 assertions, 150 passed, 0 failed
Manual  Application.EnableEvents = False → DP_Show → still False
Manual  DP_Show / DP_Close / drag / WinAPI styling toggled off and on
```

Two defects in the harness itself were found during this release and are
**not** fixed here:

- Suite-level failures report `Error 0 -`, because the handler executes
  `On Error Resume Next` before reading `Err`, and any `On Error` statement
  resets the `Err` object. Every suite except the new one is affected.
  ([#18](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/18))
- An aborted run leaves `Application` state and worksheets behind, and the next
  run then fails during setup with
  `1004 — Method 'Add' of object 'Sheets' failed`. Observed during this release.
  ([#19](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/19))

There is no workflow that compiles or tests this component. A hosted runner has
no Excel, so validation remains a manual step on a real host; automating the
parts that can run without Excel is tracked in
[#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15).

### 🔗 Compatibility

| Question | Answer |
|---|---|
| Existing calls affected | ✅ none |
| Backward compatible | ✅ yes |
| Release type | 🩹 patch |
| Components to replace | ⚠️ `M_DatePicker.bas` and `M_cDP_Test.bas` |

- No public procedure was added, removed or renamed.
- No existing parameter changed name, position, type or default.
- No enum member or value changed.
- `M_Picker_EnsureManager` gained an **optional** `ByRef` parameter. All four
  call sites compile unchanged.
- Error `vbObjectError + 512` is retired. Any external code testing for that
  specific number will no longer see it; the condition it guarded — Excel events
  could not be re-enabled — is no longer treated as an error. Errors `513` and
  `514` are unchanged.
- **One behavior is newly observable.** A caller that relied on `DP_Show`,
  `DP_Start` or `DP_Preload` to clear a stuck `Application.EnableEvents = False`
  no longer gets that side effect. This is intentional, and `DP_RepairRuntime`
  is the replacement.

### ⚠️ Known limitations

Two P1 defects ship open. Both are safe to work with once you know they exist,
and both are documented in the README.

- **A selected cell inside an Excel Table data column can write the entire data
  column.** This applies to calendar selection, `DP_Today` and `DP_Now`, and it
  overwrites existing values and formulas in that column. Keep version history
  or backups for workbooks that use table write-back. Deferred to `v1.2.0`,
  where the fix adds an explicit fill command, a resolved-target preview, and a
  structured write result.
  ([#13](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/13))

- **The runtime has no ownership model.** The component registers process-wide
  Excel surfaces — the keyboard shortcut, the context-menu entry, `Application`
  events, the live-clock timer, worksheet icons and registry settings — without
  one. Two copies in a single Excel session interfere: either can remove the
  other's registrations and delete the other's worksheet icons. Do not run the
  embedded source and the `.xlam` in the same session, and do not embed the
  picker into multiple workbooks that will be open at once. `v1.2.0` adds
  duplicate detection; the full broker is `v1.3.0`.
  ([#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37),
  [#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14))

Also open, and lower impact:

- Window handle resolution matches on caption, which is not a durable window
  identity. This only becomes ambiguous when two DatePicker forms are loaded at
  once — the scenario above. A caption-token approach was implemented and
  reverted: MSForms re-applies `WS_CAPTION` on every `Caption` assignment, so it
  restored the title bar on a borderless form.
  ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14))
- A window style transaction that fails after committing the style write leaves
  the form half-applied, and a later call cannot repair it.
  ([#20](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/20))
- Accessibility, high-DPI and high-contrast behavior are neither tested nor
  documented.
  ([#29](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/29))

---

## [1.1.0] - 2026-06-17

> ✨ **Minor** · add-in distribution and lifecycle API

Backfilled from the repository history. This entry is less detailed than those
above it because it was reconstructed rather than written at release time.

### ➕ Added

- Prebuilt `DATETIMEPICKER.xlam` add-in, published as a GitHub Release asset for
  users who want the picker across every workbook without importing source.
- `DP_Preload` — loads and hides `UF_DatePicker` at startup so the first real
  open is instant. Best-effort; a failed preload never blocks normal use.
- `DP_Hide` — hides the form instead of unloading it, keeping it warm for fast
  reuse. Pairs with `DP_Preload`.
- `UF_DayGrid_BuildIndexMap` — a single case-insensitive dictionary mapping both
  the background-label and text-label names of each day cell to the same numeric
  index, replacing a per-render date cache that was cleared and rebuilt.
- `UF_DayCell_ApplyDateStateFast` — paints one day cell from already-resolved
  label references, avoiding repeated cache probing during a full grid refresh.
- Daily traffic export workflow, writing a CSV history to the orphan
  `traffic-history` branch.
- `dist/README.md` pointing users to the Releases page.

### 🔧 Changed

- The regression harness moved from `src/classes/` to `test/`, where it belongs.
- Weekend-highlight and other render settings are cached for the duration of a
  full grid refresh rather than re-read per cell.

### 🧪 Validation

Validated manually in desktop Microsoft Excel. No machine-readable evidence was
produced for this release.

---

## [1.0.0] - 2026-05-16

> 🎉 **Initial release**

Backfilled from the repository history.

### ➕ Added

- Modeless Date / Time Picker UserForm, built at runtime.
- `cDatePickerManager` — application-level event manager coordinating worksheet
  selection, workbook lifecycle and UI refresh.
- `cDatePickerLabelHook` — `WithEvents` router giving runtime-created labels
  click, hover and optional drag events.
- Public API: `DP_Start`, `DP_Show`, `DP_Click`, `DP_Close`, `DP_Today`,
  `DP_Now`, `DP_RepairRuntime`.
- Registry-backed settings under the `VBA_DATETIMEPICKER` application name, with
  an in-form settings panel across Display, Behavior and Integration pages.
- Entry points: Ribbon callbacks, right-click menu, in-grid worksheet icon, and
  the `Ctrl + Shift + D` keyboard shortcut.
- Optional WinAPI styling — borderless form, mouse positioning, and drag from a
  passive header surface.
- Regression harness with per-area suites.
- Demo workbook and builder.

---

[Unreleased]: https://github.com/danielep71/VBA-DATETIMEPICKER/compare/v1.3.0...HEAD
[1.3.0]: https://github.com/danielep71/VBA-DATETIMEPICKER/compare/v1.2.3...v1.3.0
[1.2.3]: https://github.com/danielep71/VBA-DATETIMEPICKER/compare/v1.2.2...v1.2.3
[1.2.2]: https://github.com/danielep71/VBA-DATETIMEPICKER/compare/v1.2.1...v1.2.2
[1.2.1]: https://github.com/danielep71/VBA-DATETIMEPICKER/compare/v1.2.0...v1.2.1
[1.2.0]: https://github.com/danielep71/VBA-DATETIMEPICKER/compare/v1.1.1...v1.2.0
[1.1.1]: https://github.com/danielep71/VBA-DATETIMEPICKER/compare/v1.1.0...v1.1.1
[1.1.0]: https://github.com/danielep71/VBA-DATETIMEPICKER/compare/v1.0.0...v1.1.0
[1.0.0]: https://github.com/danielep71/VBA-DATETIMEPICKER/releases/tag/v1.0.0
