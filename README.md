<div align="center">

# 📅 VBA Date / Time Picker

### A modern, source-first Date / Time Picker for Excel VBA

**Modeless UX · Safe worksheet write-back · Right-click and in-grid access · Optional Ribbon · Settings namespaces · Provider coexistence · Structured diagnostics · Regression harness**

<br>

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-32%20%2F%2064--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](https://github.com/danielep71/VBA-DATETIMEPICKER)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](#requirements)
[![Source](https://img.shields.io/badge/Source-v1.3.0-6f42c1?style=for-the-badge)](#release-status)
[![Tests](https://img.shields.io/badge/Regression_v1.3.0-1402%2F1402-2ea44f?style=for-the-badge)](#regression-testing)
[![License](https://img.shields.io/badge/License-Apache_2.0-2ea44f?style=for-the-badge)](LICENSE)

<br>

[![OpenSSF Best Practices](https://www.bestpractices.dev/projects/17683/badge)](https://www.bestpractices.dev/projects/17683)
[![Release](https://img.shields.io/github/v/release/danielep71/VBA-DATETIMEPICKER?style=flat-square&label=release&color=217346)](https://github.com/danielep71/VBA-DATETIMEPICKER/releases)
[![Last commit](https://img.shields.io/github/last-commit/danielep71/VBA-DATETIMEPICKER/main?style=flat-square&label=last%20commit&color=217346)](https://github.com/danielep71/VBA-DATETIMEPICKER/commits/main)
[![Downloads](https://img.shields.io/github/downloads/danielep71/VBA-DATETIMEPICKER/total?style=flat-square&label=downloads&color=217346)](https://github.com/danielep71/VBA-DATETIMEPICKER/releases)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-DATETIMEPICKER%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=flat-square&label=clones)](https://github.com/danielep71/VBA-DATETIMEPICKER)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-DATETIMEPICKER%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=flat-square&label=visitors%20(14d))](https://github.com/danielep71/VBA-DATETIMEPICKER)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-DATETIMEPICKER%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=flat-square&label=visits)](https://github.com/danielep71/VBA-DATETIMEPICKER)
[![P1 issues](https://img.shields.io/github/issues/danielep71/VBA-DATETIMEPICKER/P1?style=flat-square&label=P1&color=B60205)](https://github.com/danielep71/VBA-DATETIMEPICKER/issues?q=is%3Aissue%20is%3Aopen%20label%3AP1)
[![P2 issues](https://img.shields.io/github/issues/danielep71/VBA-DATETIMEPICKER/P2?style=flat-square&label=P2&color=D93F0B)](https://github.com/danielep71/VBA-DATETIMEPICKER/issues?q=is%3Aissue%20is%3Aopen%20label%3AP2)
[![P3 issues](https://img.shields.io/github/issues/danielep71/VBA-DATETIMEPICKER/P3?style=flat-square&label=P3&color=FBCA04)](https://github.com/danielep71/VBA-DATETIMEPICKER/issues?q=is%3Aissue%20is%3Aopen%20label%3AP3)
[![Stars](https://img.shields.io/github/stars/danielep71/VBA-DATETIMEPICKER?style=flat-square&color=bf8700)](https://github.com/danielep71/VBA-DATETIMEPICKER)

<br>

**No installer for source import · No admin rights required for embedded use · No COM add-in · No third-party DLL · No external runtime dependency**

[Project website](https://danielep71.github.io/VBA-DATETIMEPICKER/)
&nbsp;·&nbsp;
[Quick start](#quick-start)
&nbsp;·&nbsp;
[Installation](#installation)
&nbsp;·&nbsp;
[Write-back safety](#write-back-safety)
&nbsp;·&nbsp;
[Public API](#public-api)
&nbsp;·&nbsp;
[Architecture](#architecture)
&nbsp;·&nbsp;
[Regression tests](#regression-testing)
&nbsp;·&nbsp;
[Wiki](https://github.com/danielep71/VBA-DATETIMEPICKER/wiki)
&nbsp;·&nbsp;
[Releases](https://github.com/danielep71/VBA-DATETIMEPICKER/releases)

---

<p align="center">
  <img width="100%"
       alt="VBA Date / Time Picker for Excel"
       src="assets/datepicker-home2.png">
</p>

---

</div>

> [!IMPORTANT]
> **Source-first deployment is the primary model.** Import the VBA source directly
> into the workbook when you want the picker to travel with the file and work on
> managed machines without add-in installation rights.
>
> A prebuilt `.xlam` remains available as a convenience for users who can install
> Excel add-ins.

> [!NOTE]
> The ready-to-run demo workbook is **not versioned as a binary in the repository**.
> Demo `.xlsm` files, and from `v1.4.0` the starter workbook, are generated from
> reviewable VBA source and distributed as GitHub Release assets.

## ✨ What this project is

**VBA Date / Time Picker** is a reusable Excel VBA component for fast, worksheet-friendly date and date-time entry.

It is designed for real workbook workflows rather than an isolated UserForm demo:

- a **modeless** Date / Time Picker that leaves Excel usable while open;
- date-only and date-time write-back through calendar selection and the **Today** and **Time** footer buttons;
- smart date-cell eligibility and initialization from existing worksheet values;
- configurable **right-click**, **in-grid icon**, **double-click**, **keyboard** and **Ribbon** entry points;
- a function, `DP_TryPickDate`, that returns the chosen date to your own macro or UserForm;
- full keyboard navigation inside the picker;
- optional compact layout, live clock and weekend highlighting;
- optional Windows title-bar styling and mouse-positioning support;
- registry-backed settings with **optional deployment namespaces**;
- a **provider lease** — introduced in `v1.2.0`, enforced on every entry path since `v1.2.1` and on the shortcut, right-click and grid-icon setters from `v1.2.3` — that keeps copies of the DatePicker from overwriting each other's Excel registrations; from `v1.4.0` several copies can run together;
- structured write-back and native-window outcomes for operations that can partially succeed;
- a regression harness that distinguishes assertion failure, cleanup failure, dirty start and incomplete execution.

The component is intentionally source-control friendly. The authoritative implementation is plain `.bas`, `.cls`, `.frm`, `.frx` and RibbonX source.

---

## ⭐ Why use it

Excel still has a surprisingly large gap between:

```text
cell needs a date
```

and:

```text
user gets a polished, reusable date-entry experience
```

This project fills that gap without requiring a custom COM component, external DLL or installer.

It is especially useful when:

- workbooks are distributed to colleagues who should not install anything;
- corporate machines are locked down;
- the VBA source itself must remain reviewable;
- the workbook needs multiple access paths rather than one hard-coded button;
- date-entry logic must coexist with protected cells, formulas and Excel Tables;
- lifecycle cleanup matters because the picker uses application-wide Excel surfaces.

---

## 🎯 Core capabilities

| Area | Capability | Current behavior |
|---|---|---|
| Picker UX | Modeless Date / Time Picker | Excel remains interactive while the form is open |
| For your own code | `DP_TryPickDate` | Modal picker that returns the chosen date to a macro or a UserForm and writes nothing |
| Calendar | Fixed 6 × 7 grid | Month/year navigation, outside-month dates and keyboard focus |
| Write-back | Calendar, Today, Time | Safe default: the current selection only |
| Excel Tables | Explicit whole-column fill | `DP_FillTableColumn` with scope confirmation |
| Formula safety | Preserve formulas by default | Formula skips are reported, not silently overwritten |
| Partial writes | Structured result | `DP_WriteResult` reports attempted, written, skipped, failed and technical-failure detail for every cell that produced an outcome |
| Right-click | Cell and Table context-menu entry, in every worksheet view | Independently configurable |
| In-grid icon | Contextual worksheet Shape | Independently configurable |
| Double-click | Opens the picker on a date cell | Off by default; turn on in the settings panel or with `M_Settings_SetOpenOnDoubleClick True` |
| Keyboard | `Ctrl + Shift + D` | On by default; turn off with `M_Settings_SetEnableKeyboardShortcut False` |
| Ribbon | RibbonX callbacks | Optional `customUI.xml` integration |
| Settings | Registry-backed | Legacy global scope or explicit deployment namespace |
| Runtime ownership | Several copies from `v1.4.0` on | One copy serves each workbook; a copy never changes what belongs to another running one. A copy at `v1.3.0` or earlier must run alone |
| WinAPI | Optional styling and positioning | 32-/64-bit aware; styling transaction is observable and recoverable |
| Testing | Regression harness | Clean-start, completion and cleanup-aware run states |

---

<p align="center">
  <img width="72%"
       alt="VBA Date / Time Picker main form"
       src="assets/datepicker-main.png">
</p>

---

<a id="quick-start"></a>

# ⚡ Quick start

To skip steps 1 and 2, start from the
[starter workbook](#option-2--start-from-the-starter-workbook): it already holds
the modules and the `ThisWorkbook` code below.

## 1. Import the production source

Import:

```text
src/modules/M_DatePicker.bas
src/modules/M_DP_Core.bas
src/modules/M_DP_Shared.bas
src/modules/M_DP_Captions.bas
src/modules/M_DP_DatePolicy.bas
src/modules/M_DP_MacroNames.bas
src/modules/M_DP_Window.bas
src/modules/M_DP_Timer.bas
src/modules/M_DP_ContextMenu.bas
src/modules/M_DP_Keyboard.bas
src/modules/M_DP_GridIcon.bas
src/modules/M_DP_GridIconAsset.bas
src/modules/M_DP_Settings.bas
src/modules/M_DP_SettingsApply.bas
src/modules/M_DP_WriteBack.bas
src/modules/M_DP_Registry.bas
src/modules/M_DP_Lease.bas
src/modules/M_DP_Runtime.bas
src/modules/M_DP_Picker.bas
src/modules/M_DP_FormBridge.bas
src/modules/M_DP_ModalPick.bas
src/modules/M_DP_DateGrid.bas
src/modules/M_DP_FormKeys.bas
src/modules/M_DP_FormLayout.bas
src/modules/M_DP_SettingsPanel.bas
src/classes/cDatePickerManager.cls
src/classes/cDatePickerLabelHook.cls
src/classes/cDatePickerKeyHook.cls
src/forms/UF_DatePicker.frm      (keep UF_DatePicker.frx beside it)
```

These compile on their own. Add `demo/M_DP_DEMO.bas` and the five builder
modules `demo/M_DEMO_*.bas` only if the workbook should offer the Ribbon **Demo**
command: production code reaches them by name, and without them **Demo** says
the demo is not installed
([#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86)).

If you use the Ribbon, also copy `src/ribbon/` into the package's `customUI/`
folder unchanged: the RibbonX part, its relationship part and the five custom
images it references ([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90)). The package's root relationship must
also point at `customUI/customUI.xml` with the Office 2007 extensibility type;
without it Excel loads no Ribbon. [RELEASING.md](RELEASING.md#7-build-release-artifacts) lists the exact
mapping, and `tools/Build-Addin.cmd` does all of this from a clean checkout
([tools/README.md](tools/README.md#build-the-add-in-and-check-its-ribbon-windows)):

```text
src/ribbon/customUI.xml
src/ribbon/_rels/customUI.xml.rels
src/ribbon/images/dp_show_picker.png
src/ribbon/images/dp_reset.png
src/ribbon/images/dp_demo.png
src/ribbon/images/dp_today.png
src/ribbon/images/dp_now.png
```

Then compile:

```text
VBA Editor → Debug → Compile VBAProject
```

> [!IMPORTANT]
> Keep `UF_DatePicker.frm` and `UF_DatePicker.frx` together. The `.frx` contains
> the binary form resources referenced by the exported `.frm`; import the `.frm`
> only, never the `.frx` on its own.

## 2. Start and stop the component with the workbook

```vb
Option Explicit

Private Sub Workbook_Open()

    ' Optional: isolate this workbook's persisted DatePicker settings.
    ' Must be called before DP_Start because DP_Start loads settings.
    ' M_Settings_SetNamespace "MyWorkbook"

    DP_Start

End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)

    DP_Stop

End Sub
```

For save/print cleanup:

```vb
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)

    If Cancel Then Exit Sub

    DP_Close
    M_GridIcon_PurgeAll

End Sub

Private Sub Workbook_BeforePrint(Cancel As Boolean)

    If Cancel Then Exit Sub

    DP_Close
    M_GridIcon_PurgeAll

End Sub
```

Do not duplicate worksheet `SelectionChange` orchestration in `ThisWorkbook`.
`cDatePickerManager` already centralizes the Application-level event flow.

## 3. Open the picker

```vb
DP_Show
```

Other common calls:

```vb
DP_Today
DP_Now
DP_Close
DP_Stop
```

These commands write to the worksheet. To get a date for a text box or a
variable, see [Return a date to your own code](#return-a-date-to-your-own-code).

## 4. Fill one Excel Table data column deliberately

Normal calendar selection, `DP_Today` and `DP_Now` write the **current selection only**: the selected cell, or each cell of a multi-cell selection. A single selected Excel Table cell is not expanded to its column.

The explicit broad-write command is:

```vb
Dim Result As DP_WriteResult

Result = DP_FillTableColumn( _
            ValueToWrite:=VBA.Date, _
            ConfirmFill:=True)
```

`DP_FillTableColumn` is a **Function returning `DP_WriteResult`**. A caller can therefore inspect exactly what happened rather than assuming every predicted cell changed.

---

<a id="installation"></a>

# 🛠️ Installation

| You want to | Use | Notes |
|---|---|---|
| Pick dates in any workbook you open | The add-in `.xlam` | Installed once per user; your workbooks stay as they are. People you send them to need the add-in too |
| See what the picker does | The demo workbook | Examples to try; not a base for your own work |
| Build a new workbook that contains the picker | The starter workbook (from `v1.4.0`) | Nothing to import; the picker travels with the file |
| Add the picker to a workbook you already have, or review every line first | The VBA source | Import the modules and add the `ThisWorkbook` code |

The four options below are the short form. For step-by-step import instructions,
general upgrade steps, deployment-model comparison and troubleshooting, see
**[INSTALLATION.md](INSTALLATION.md)**. Version-specific upgrade effects are in the
**Compatibility** notes of [CHANGELOG.md](CHANGELOG.md) (from `1.1.1` onward).

## Option 1 — embed the source in a workbook

Best for:

```text
shared workbooks
locked-down corporate desktops
portable business tools
source-controlled VBA projects
```

Steps:

1. Open the target workbook.
2. Press `Alt + F11`.
3. Import the production files listed above.
4. Ensure the Microsoft Forms library required by the UserForm is available.
5. Add the thin workbook lifecycle calls.
6. Compile the VBA project.
7. Save as `.xlsm` or `.xlsb`.

No installer or admin rights are required merely to embed the VBA source.

## Option 2 — start from the starter workbook

From `v1.4.0`, download:

```text
DATETIMEPICKER-starter-vx.y.z.xlsm
```

from the repository's [Releases](https://github.com/danielep71/VBA-DATETIMEPICKER/releases) page,
check its SHA-256 against the one published there, and build your application in
it ([#338](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/338)).
It is a macro-enabled workbook with every module of the list above, the
`ThisWorkbook` code of the quick start and one sheet, **Start here**, with a date
cell to try the picker on. The picker starts when the workbook opens and stops
when it closes. Delete the sheet when you no longer need it.

It has no demo, no test module and no Ribbon group: open the picker with the
in-grid icon, a right-click or `Ctrl + Shift + D`. To add the Ribbon group, see
[Import the production source](#1-import-the-production-source). Give your
application its own settings with `M_Settings_SetNamespace` before `DP_Start`.

It can be open together with the add-in and with other workbooks that contain the
picker; see [Several copies in one Excel process](#-several-copies-in-one-excel-process).
To move to a later release, replace the modules as
[INSTALLATION.md](INSTALLATION.md#upgrade) describes: your workbook does not
update itself.

## Option 3 — use the demo workbook

Download:

```text
DATETIMEPICKER-demo-vx.y.z.xlsm
```

from the repository's [Releases](https://github.com/danielep71/VBA-DATETIMEPICKER/releases) page.

The binary demo is generated from:

```text
demo/M_DP_DEMO.bas
demo/M_DEMO_BUILDER.bas
demo/M_DEMO_FASTMODE.bas
demo/M_DEMO_FORMAT.bas
demo/M_DEMO_TABLE.bas
demo/M_DEMO_BUTTONS.bas
```

rather than maintained as a hand-edited committed workbook.

The demo source can build the worksheet through:

```vb
DP_Demo_CreateDemoSheet
```

The released demo workbook opens on a **Start** sheet: a cover with the
version and source commit of the build, links to the project, its Releases page
and the user manual, and, when macros are disabled, a line saying that the
picker needs them. The cover fills the window at any size and proportions, and
with macros enabled its text is zoomed to the window. Its demo sheet is hidden
until you choose
**Home → Date / Time Picker → Demo** (the drop-down part of **Show Picker**).

## Option 4 — install the `.xlam`

Download the add-in asset from
[GitHub Releases](https://github.com/danielep71/VBA-DATETIMEPICKER/releases). At
`v1.3.0` it is:

```text
DATETIMEPICKER.v1.3.0.xlam
```

Take the exact name from the Release page and check its SHA-256 against the one
published there.

Use this when you want the DatePicker available across workbooks and your Excel policy allows add-in installation.

With the add-in, **Demo** builds the demo sheet in a new workbook unless an open
workbook already holds it. That workbook starts with a **Start** sheet, the same
cover with the add-in's version, that says what it is; clicking **Demo** again
hides the demo sheet and shows **Start**. You can close the workbook without
saving it ([#248](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/248)).

> [!CAUTION]
> Do not mix a `v1.2.0` provider with a pre-`v1.2.0` provider and assume the new
> ownership protection applies. Older copies do not participate in the lease
> protocol.

---

<a id="write-back-safety"></a>

# 🛡️ Write-back safety

`v1.2.0` changes the write-back model from implicit/destructive to explicit/reportable.

## Selected table cells are single-cell by default

Historically, selecting one cell inside an Excel Table data column could expand the write to the whole data column.

The safe default is now:

```text
calendar selection
DP_Today
DP_Now
    ↓
current selection only
(never expanded to the table column)
```

Whole-column fill is still supported, but must be requested deliberately:

```text
DP_FillTableColumn
    ↓
resolve table data column
    ↓
show scope when confirmation is enabled
    ↓
write through the normal engine
```

## Formulas are preserved by default

| Cell state | Default action | Reported as |
|---|---|---|
| Empty | Write | Written |
| Literal value | Overwrite | Written |
| Ordinary formula | Preserve | Formula skip |
| Formula returning a date | Preserve | Formula skip |
| Protected + locked | Preserve | Locked skip |
| Array-formula cell | Do not mutate | Failure |
| Other write failure | Do not silently hide | Failure |

A displayed date is not the same thing as permission to destroy the formula that produced it.

For advanced callers, ordinary formulas can be replaced explicitly:

```vb
Result = DP_FillTableColumn( _
            ValueToWrite:=VBA.Date, _
            ConfirmFill:=True, _
            OverwriteFormulas:=True)
```

The override is per-call and is not persisted as a user setting.

## One structured write result

```vb
Public Type DP_WriteResult
    AttemptedCount          As Double
    WrittenCount            As Double

    LockedSkippedCount      As Double
    LockedSkippedAddresses  As String

    FormulaSkippedCount     As Double
    FormulaSkippedAddresses As String

    FailedCount             As Double
    FailedAddresses         As String

    ResolvedTargetAddress   As String
    ExpandedToTableColumn   As Boolean
    TableName               As String
    ColumnName              As String
    AreasCount              As Long

    EventsDisabledByCaller  As Boolean

    TechnicalFailureOccurred    As Boolean
    TechnicalFailureStep        As String
    TechnicalFailureNumber      As Long
    TechnicalFailureDescription As String
End Type
```

Completed results obey:

```text
AttemptedCount =
    WrittenCount +
    LockedSkippedCount +
    FormulaSkippedCount +
    FailedCount
```

A result with `TechnicalFailureOccurred = True` does **not** obey that identity. An unexpected error stops population rather than continuing to mutate the workbook, so the result reports only the outcomes observed before the fault, and `TechnicalFailureStep`, `TechnicalFailureNumber` and `TechnicalFailureDescription` carry the original cause. Test for `TechnicalFailureOccurred` before reconciling counts.

Skipped/failed address lists are worksheet-qualified and bounded for diagnostics while the counts remain exact. The bound is applied **per write operation**, not per target area, and independently per outcome category: locked, formula-skipped and failed each retain up to 25 addresses across the whole operation, however many areas it spans.

The structured address fields contain worksheet addresses only. When a category retains fewer addresses than it classified, the shortfall is reported in the human-readable description rather than by a marker inside the address list.

Example:

```vb
Dim Result As DP_WriteResult

Result = DP_FillTableColumn( _
            ValueToWrite:=DateSerial(2027, 3, 31), _
            ConfirmFill:=False)

Debug.Print "Attempted: "; Result.AttemptedCount
Debug.Print "Written:   "; Result.WrittenCount
Debug.Print "Formula:   "; Result.FormulaSkippedCount
Debug.Print "Locked:    "; Result.LockedSkippedCount
Debug.Print "Failed:    "; Result.FailedCount
```

---

## 🧠 Smart activation and date eligibility

The picker can initialize from date-like worksheet context, including:

- empty date-formatted cells;
- existing dates;
- existing date-times;
- supported date display formats;
- formulas whose displayed value is date-like.

Formula eligibility and formula overwrite policy are deliberately different:

```text
formula displays a date
    → picker may open from that date

user selects a new date
    → formula remains unless the caller explicitly opts into overwrite
```

---

## 🖱️ Entry points

The Date / Time Picker can be reached through:

- direct `DP_Show`;
- right-click menu;
- in-grid icon;
- double-click on a date cell, when turned on;
- `Ctrl + Shift + D`;
- RibbonX `Ribbon_ShowPicker`;
- a workbook-specific button or macro supplied by the host.

The arrow under the Ribbon **Show Picker** button opens a menu:

```text
Insert Today    writes today's date, as DP_Today does
Insert Now      writes the current date and time, as DP_Now does
----------
Reset           repairs the runtime
Demo            shows or hides the demo sheet
```

**Insert Today** and **Insert Now** write to the current selection without
opening the picker, so they also reach a General or Text cell, or a new
column, where the in-grid icon and the right-click entry do not appear. They
follow the same write-back rules as `DP_Today` and `DP_Now`: every cell of a
multi-cell selection, no table-column expansion, and the protection and
formula checks. A refused or partial write is reported as those macros report
it ([#256](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/256)).

The four built-in interactive access paths are **independently configurable**:

```text
right-click
in-grid icon
keyboard shortcut
double-click        off by default
```

All four may be disabled at the same time.

That is valid configuration, not a state the component silently "repairs" by taking a global shortcut on the user's behalf.

---

<a id="open-on-double-click"></a>

## 🖱️ Open on double-click

From `v1.4.0` a double-click on a date cell can open the picker
([#99](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/99)). A
double-click normally starts editing in the cell, so this is **off by default**.
Turn it on with **Open on double-click** on the **Integration** tab of the
settings panel, or from code:

```vb
M_Settings_SetOpenOnDoubleClick True   ' False turns it off again
```

The picker opens, and Excel's own action is cancelled, only when all of this is
true:

- the double-clicked cell, or merged cell, is the whole selection;
- it holds a date or has a date or time format, as for the in-grid icon;
- the picker may write it: no formula, no array formula, no value of a dynamic
  array, no locked cell on a protected sheet, and no cell of a PivotTable;
- this copy serves the workbook (see
  [Which copy serves a workbook](#which-copy-serves-a-workbook)).

Otherwise the double-click does what it always does in Excel. When the
workbook's own `BeforeDoubleClick` code has already set `Cancel = True`, the
picker stays out and the flag stays as it is. `F2` still edits a date cell.

---

## ⌨️ Keyboard behavior

### Open from Excel

```text
Ctrl + Shift + D
```

The shortcut is **enabled by default** (`DP_DEFAULT_ENABLE_KEYBOARD = True`) and
is registered when the runtime starts. The settings panel has no control for it;
turn it off, or back on, from code:

```vb
M_Settings_SetEnableKeyboardShortcut False   ' True turns it back on
```

The choice is saved as `EnableKeyboardShortcut` in the active settings scope and
takes effect at once in the copy that runs the Date / Time Picker. Set before
`DP_Start`, it is applied when the runtime starts. From an add-in host, run it with
`Application.Run "'<add-in file name>'!M_Settings_SetEnableKeyboardShortcut", False`.

### Navigate inside the picker

| Key | Action |
|---|---|
| `←` / `→` | Previous / next day |
| `↑` / `↓` | Previous / next week |
| `PageUp` / `PageDown` | Previous / next month |
| `Ctrl + PageUp` / `Ctrl + PageDown` | Previous / next year |
| `Home` / `End` | First / last day of displayed month |
| `Enter` / `Space` | Select highlighted date |
| `M` | Open month picker |
| `Y` | Open year picker |
| `S` | Open settings |
| `T` | Write Today |
| `N` | Write Now |
| `Esc` | Dismiss overlay or close picker |

In the month and year pickers the arrows move the highlight, `PageUp` /
`PageDown` move by twelve years and `Enter` or `Space` chooses. In the settings
`Tab` and `Shift + Tab` move between the controls, `Space` toggles a check box,
`Ctrl + PageUp` / `Ctrl + PageDown` change tab, `Enter` saves and `Esc` closes
without saving. `S` does nothing in the modal picker of `DP_TryPickDate`, which
has no settings. [docs/ACCESSIBILITY.md](docs/ACCESSIBILITY.md) has the full list
and the focus order.

Letter shortcuts are ignored when Ctrl or Alt is pressed so the form does not unnecessarily steal broader Excel/add-in key combinations.

### Application-wide shortcut limitation

`Application.OnKey` is application-wide and Excel exposes no getter for the assignment it replaces.

Therefore, while `Ctrl + Shift + D` is enabled (the default):

```text
third-party binding
    ↓
DatePicker registration
    ↓
third-party binding may be displaced
```

The DatePicker cannot read, save or later restore that predecessor.

Removing the DatePicker shortcut restores **Excel default handling**, not an unknown prior macro.

If the key matters to another workbook/add-in, turn the DatePicker shortcut off (`M_Settings_SetEnableKeyboardShortcut False`) and use `DP_Show`, the Ribbon, or your own button.

---

<p align="center">
  <img width="72%"
       alt="VBA Date / Time Picker settings panel"
       src="assets/datepicker-settings.png">
</p>

---

## ⚙️ Settings and persistence

Settings are stored through VBA registry persistence.

### Default scope

Without a custom namespace:

```text
HKCU\Software\VB and VBA Program Settings\VBA_DATETIMEPICKER
```

This is intentionally backward compatible.

It is **per Windows user**, not per workbook.

So two deployments that never run simultaneously can still share saved preferences if they both use the default namespace.

### Isolate one deployment

Configure a namespace **before settings are loaded**:

```vb
Private Sub Workbook_Open()

    M_Settings_SetNamespace "TreasuryTool"
    DP_Start

End Sub
```

Persistence then uses:

```text
VBA_DATETIMEPICKER__TreasuryTool
```

Read the configured namespace with:

```vb
Debug.Print M_Settings_GetNamespace()
```

An empty string means the legacy/default scope.

### Namespace contract

```text
configure namespace
    ↓
first settings load
    ↓
namespace locked for the project/session
```

Changing it after settings have already loaded is refused. That avoids loading values from one scope and later saving them into another.

A custom namespace:

- starts from DatePicker defaults;
- does not automatically import the legacy global values;
- is not derived from workbook name/path;
- is not derived from the software version.

Those choices keep persistence stable across rename, move, Save As and upgrades.

### Typical settings

| Area | Examples |
|---|---|
| Display | First day of week, local names, live clock, compact mode, weekend highlighting |
| Behavior | Close after selection, allow outside-month selection |
| Integration | Right-click, in-grid icon, double-click, keyboard shortcut (programmatic only — the panel has no control for it), WinAPI styling |
| Advanced | Holiday callback (saved only, see below) |

The first three areas follow the settings panel tabs; the holiday callback and the
keyboard shortcut have no panel control. The registry sections are grouped
differently:

| Registry section | Values |
|---|---|
| `Display` | `FirstDayOfWeek`, `UseLocalNames`, `HighlightWeekends` |
| `Behavior` | `AllowOutsideMonth`, `CloseAfterSelection`, `ClockMode` (live clock), `SizeMode` (compact mode) |
| `Features` | `ShowRightClick`, `ShowGridIcon`, `OpenOnDoubleClick`, `EnableKeyboardShortcut` |
| `Advanced` | `UseWinAPI`, `HolidayCallback` |

The holiday callback is saved, but the calendar does not call it yet: setting it
changes nothing you can see
([#365](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/365)). Showing the
holidays is planned with the date rules of
[#327](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/327).

When a `Behavior` value is missing, it is read from the legacy `Display` section.

The persisted namespace is a **configuration scope**. It is not the runtime-provider identity described below.

---

## 🔒 Several copies in one Excel process

Many DatePicker surfaces are application-wide or use fixed shared identifiers:

```text
Application.OnKey
cell context-menu control
Application events
Application.OnTime timer
grid-icon naming
```

Copies of the DatePicker must therefore not silently register over one another.
Through `v1.3.0` a second copy was refused. From `v1.4.0` copies run together
([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)): each one
records what belongs to it, and one copy serves each workbook.

### Which copy serves a workbook

```text
the workbook contains a running copy
    → that copy

otherwise
    → the add-in that started first
    → without an add-in, the copy that started first
```

The rule covers what appears or reacts by itself:

| Surface | Behavior |
|---|---|
| In-grid icon | Shown by the copy that serves the workbook |
| Right-click entry | One entry, from the copy that serves the active workbook |
| Double-click on a date cell | Opens the picker of the copy that serves the workbook. If the setting is off in that copy, the double-click stays with Excel |
| `Ctrl + Shift + D` | Opens the picker of the copy that serves the active workbook. If the shortcut is off in that copy, no copy holds the key |

A call always runs in the copy that was called: `DP_Show`, a Ribbon button or a
macro. A copy that serves no workbook at the moment stays usable that way.

When a copy stops or closes, the others take over at their next event: activating
a workbook, selecting a cell or right-clicking. A copy that starts can likewise
need one more selection before its icon replaces the one already on the sheet.

Copies that use the same [settings namespace](#namespace-contract) share their
saved settings, and each one reads them when it starts.

On the Mac a second copy is still refused.

### Provider lease

The lease, introduced in `v1.2.0`, is an entry in a list of the copies running in
the Excel process. From `v1.4.0` the list is one environment variable of that
process ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)):

```text
VBA_DATETIMEPICKER_RUNTIME_REGISTRY
```

An entry holds an ephemeral owner token and the name of the workbook that
contains the copy.

The list is:

```text
the same for every VBA project and every workbook window
unaffected by a VBA project reset
not stored in the Windows registry or on disk
gone when the Excel process ends
```

A process that Excel starts inherits a copy of the variable, workbook names
included.

Through `v1.3.0` the lease was a hidden temporary command bar,
`__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__`. Excel keeps a separate set of
command bars for each workbook window, so it could be missing from the window in
front. The bar is still written, for earlier releases to read; see
[Mixed-version boundary](#mixed-version-boundary).

### Startup

```text
lease free
    → first current-version provider acquires
    → shared registrations may start

lease already owned by another copy from v1.4.0 on
    → second copy acquires a lease of its own
    → registrations of the first copy remain untouched

lease owned by a copy at v1.3.0 or earlier
    → second copy refused, owner remains untouched

lease left by a copy whose workbook is no longer open
    → entry removed, provider acquires

any later entry path
    → DP_Show, DP_Preload, DP_Click, DP_OpenForActiveCell,
      keyboard, Ribbon_ShowPicker
    → ownership re-proved before the manager is reached

shortcut, right-click or grid-icon setter
    → value saved in every copy
    → applied only by a copy that is running
```

Acquisition occurs **before** shared registration. A provider that registered first and checked ownership afterwards would already have caused the collision the lease is meant to prevent.

Since `v1.2.1` this admission check runs on **every** runtime entry path. Through `v1.2.0` only `DP_Start` consulted the lease, so a refused copy could still reach the manager by another route and register shared state it later removed ([#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37)).

From `v1.2.3` the settings setters that drive shared Excel state check ownership too. Through `v1.2.2`, `M_Settings_SetEnableKeyboardShortcut`, `M_Settings_SetShowRightClick` and `M_Settings_SetShowGridIcon` applied their value at once in any copy, so a copy that did not own the runtime could rebind `Ctrl + Shift + D` or add and remove the owner's right-click entry and grid icons. They now save the value in every copy but apply it only in a copy that is running. A copy that is not running shows nothing, and `DP_Start` applies the saved value; if it cannot run in this session, it reports the same refusal as the entry points ([#194](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/194)).

### Teardown and repair are guarded too

A copy that is not running cannot call:

```text
DP_Stop
DP_RepairRuntime
```

and dismantle the runtime of one that is. A running copy stops or repairs only
itself: the entries, icons and shortcut of other running copies stay. A repair
also removes what copies that closed left behind.

Ownership is checked before destructive lifecycle operations.

A non-owner `DP_Stop` touches nothing and never shows a message: it runs at
Excel exit, where the operator cannot act on it. It writes one line to the
Immediate Window instead. A copy that still holds its token but whose entry
has vanished registers again and stops as the owner
([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113), [#115](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/115)).
A copy that cannot run is still reported when it starts or opens the picker.

The Ribbon **Reset** command reports success only from the recorded outcome of
the operation it ran, never from the fact that the call returned
([#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89)). In a copy that is not running, Reset starts the runtime with
`DP_Start` instead of refusing a repair, so it also recovers a copy whose
`Workbook_Open` did not start it. It takes nothing from another running copy.

Through `v1.2.0` this guard was reachable around: a refused copy could not call `DP_Stop` or `DP_RepairRuntime`, but it could register shared state through an unguarded entry path and remove the owner's during its own teardown.

### Stale lease

From `v1.4.0` the two usual causes of a stale lease recover by themselves
([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)):

```text
VBA project reset
    → the copy finds its entry by the name of its workbook
    → same token, so its right-click entry and grid icon are its own again

workbook closed without DP_Stop
    → its entry is removed by any copy that runs, at its next event,
      or by the next one that starts
```

What belongs to the reset copy stays untouched while its workbook is open. A
workbook saved under another name right after a reset, before the DatePicker is
used again, is no longer recognized: its entry counts as left by a closed copy,
and the DatePicker starts there as a new one.

Everything else still fails closed:

```text
list cannot be interpreted
    → no copy is admitted
    → no copy changes it
```

Restarting Excel clears the list.

When you are certain no other DatePicker copy is running, an explicit operator recovery command exists:

```vb
DP_ForceReleaseProviderLease
```

> [!CAUTION]
> `DP_ForceReleaseProviderLease` deliberately releases without proving ownership.
> Use it only when you know the session contains no other live DatePicker provider.
> Restarting Excel is the safer recovery when uncertain.

### Mixed-version boundary

```text
v1.4.0 + v1.4.0
    → both run; one serves each workbook

v1.4.0 + v1.2.1 to v1.3.0
    → each side reads the other's lease command bar
    → refused only when the second copy starts from a window that shows the bar

v1.2.1 to v1.3.0, two copies
    → second provider refused on every entry path that sees the bar
    → a v1.2.1 or v1.2.2 copy still applies its shortcut, right-click
      and grid-icon setters without the lease

v1.2.1 or later + v1.2.0
    → v1.2.0 admits the lease only at DP_Start
    → not protected on any other entry path

v1.2.x + pre-v1.2.0
    → older copy has no lease protocol at all
    → ownership protection cannot be guaranteed
```

This is a compatibility boundary, not something the new provider can repair on behalf of already released older code.

---

<a id="public-api"></a>

# 🧩 Public API

The project deliberately keeps the normal consumer surface small even though VBA callbacks and cross-module architecture require additional `Public` procedures internally.

Every technically public declaration in a production standard module is
classified exactly once in [`src/public-surface.json`](src/public-surface.json):

| Classification | Meaning |
|---|---|
| `supported` | Consumer contract covered by Semantic Versioning |
| `callback` | Public only because Excel or RibbonX resolves it by name |
| `internal` | Implementation surface; may change or disappear without notice |

The manifest also records each symbol's signature and invocation channels:
direct VBA call, Alt+F8 or assigned control, Ribbon `onAction`, CommandBar or
Shape `OnAction`, `Application.OnKey`, `Application.OnTime`, use by another
production component, the regression harness and the demo.
`tools/check_public_surface.py` recomputes what the source shows and fails on an
unclassified addition, a changed or removed supported signature, an orphaned or
unbound callback, or a README list that disagrees with the manifest. The two
lists below are checked against it.

<!-- public-surface:supported -->

## Primary consumer API

| Member | Kind | Purpose |
|---|---|---|
| `DP_Start` | `Sub` | Start runtime integrations and ensure the manager is available |
| `DP_Stop` | `Sub` | Stop the owning provider and clean transient runtime resources |
| `DP_Show` | `Sub` | Open or refresh the picker for the active worksheet context |
| `DP_Close` | `Sub` | Close the picker and stop form-level runtime activity |
| `DP_Preload` | `Sub` | Load/hide the form once for fast first use |
| `DP_Hide` | `Sub` | Hide while keeping the form loaded |
| `DP_Today` | `Sub` | Write today's date to the current target |
| `DP_Now` | `Sub` | Write today's date plus current time |
| `DP_TryPickDate` | `Function → Boolean` | Show the picker as a modal window and return the chosen date to the caller; writes nothing (see [below](#return-a-date-to-your-own-code)) |
| `DP_FillTableColumn` | `Function → DP_WriteResult` | Explicitly fill the selected Excel Table data column; formula-safe by default |
| `DP_RepairRuntime` | `Sub` | Explicit runtime repair path; may re-enable events |
| `DP_ForceReleaseProviderLease` | `Sub` | Operator-only recovery for a stranded provider lease |
| `M_GridIcon_PurgeAll` | `Sub` | Remove every in-grid icon; the host template calls it before save and print |
| `M_Settings_SetNamespace` | `Sub` | Select an isolated persisted settings namespace before first settings load |
| `M_Settings_GetNamespace` | `Function → String` | Return configured namespace; empty means the legacy scope |

## Return a date to your own code

`DP_TryPickDate` asks the user for a date and gives it to your macro or
UserForm. It works in 32-bit and 64-bit VBA without an ActiveX control
([#328](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/328)):

```vb
Private Sub cmdCalendar_Click()

    Dim SelectedDate As Date

    If DP_TryPickDate(SelectedDate, Me.txtDate.Value) Then
        Me.txtDate.Value = SelectedDate
    End If

End Sub
```

```text
DP_TryPickDate(ByRef SelectedDate As Date,
               Optional ByVal InitialDate As Variant,
               Optional ByVal IncludeTime As Boolean = False) As Boolean
```

- The picker opens as a **modal** window: your code waits until it closes.
- `True` means the user chose a date. `False` means the user pressed `Esc` or
  closed the picker, or an error occurred; `SelectedDate` then keeps its value.
  The function never raises: an error is written to the Immediate window.
- The calendar opens on `InitialDate`. When it is missing, empty or not a date,
  the calendar opens on today; so it does for January 100 and December 9999,
  which the calendar cannot show. A text is read with the regional settings of
  Windows, like every date text in VBA. A number, such as the value of
  `Range.Value2`, is not a date: convert it with `CDate` first.
- It writes to no worksheet and does not change the selection.
- It works with and without `DP_Start`, and registers no shortcut, right-click
  entry, event or timer. A picker that is already open stays open and unchanged.
- The first day of the week, the language, the weekends and the other display
  settings apply. The settings panel is not available, and the footer shows the
  time at which the picker was opened.
- Only one call can be open at a time; a second one returns `False`.
- Your project must hold the DatePicker source, or have a reference to the
  project that does (**Tools → References**). `Application.Run` is not a way to
  call it from outside: it passes arguments by value, so the date never comes
  back.

With `IncludeTime:=True` the result has a time too:

| The user chooses | Result |
|---|---|
| a day, by mouse or keyboard, or **Today** | that day with the time of `InitialDate`; with the current time when `InitialDate` has no time or is midnight |
| **Time** | the current date and time |

Without `IncludeTime` the result is always a date alone.

## Settings setters and getters

Each persisted setting has a setter and getter pair. A setter saves the value
and applies it at once. The setters that change the shortcut, right-click entry
or grid icons apply it only in a copy that is running; any other copy saves the
value and leaves those shared registrations alone, reporting a refusal if it
cannot run in the session
([#194](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/194)).

| Setting | Setter | Getter |
|---|---|---|
| First day of week | `M_Settings_SetFirstDayOfWeek` | `M_Settings_GetFirstDayOfWeek` |
| First day of week, as text | `M_Settings_SetFirstDayOfWeekText` | `M_Settings_GetFirstDayOfWeekText` |
| Local day and month names | `M_Settings_SetUseLocalNames` | `M_Settings_GetUseLocalNames` |
| Keyboard shortcut (see [Open from Excel](#open-from-excel)) | `M_Settings_SetEnableKeyboardShortcut` | `M_Settings_GetEnableKeyboardShortcut` |
| Right-click entry | `M_Settings_SetShowRightClick` | `M_Settings_GetShowRightClick` |
| In-grid icon | `M_Settings_SetShowGridIcon` | `M_Settings_GetShowGridIcon` |
| Open on double-click (see [Open on double-click](#open-on-double-click)) | `M_Settings_SetOpenOnDoubleClick` | `M_Settings_GetOpenOnDoubleClick` |
| Native window behavior | `M_Settings_SetUseWinAPI` | `M_Settings_GetUseWinAPI` |
| Outside-month selection | `M_Settings_SetAllowOutsideMonthSelection` | `M_Settings_GetAllowOutsideMonthSelection` |
| Weekend highlight | `M_Settings_SetHighlightWeekends` | `M_Settings_GetHighlightWeekends` |
| Close after selection | `M_Settings_SetCloseAfterSelection` | `M_Settings_GetCloseAfterSelection` |
| Clock mode | `M_Settings_SetClockMode` | `M_Settings_GetClockMode` |
| Size mode | `M_Settings_SetSizeMode` | `M_Settings_GetSizeMode` |
| Holiday callback (saved only, see [Typical settings](#typical-settings)) | `M_Settings_SetHolidayCallback` | `M_Settings_GetHolidayCallback` |

`M_Settings_UseLocalNames` is the older name of `M_Settings_SetUseLocalNames`
and is kept for existing callers.

## Public result types

### `DP_WriteResult`

Structured worksheet write-back outcome, including:

```text
attempted
written
locked skips
formula skips
failures
resolved target
table expansion metadata
area count
technical-failure detail (occurred, step, number, description)
caller event state
```

### `DP_WindowStyleResult`

Structured result of the borderless-window styling transaction:

```text
Attempted
Applied
Committed
RolledBack
RecoveryRequired
FailedStep
LastApiError
```

This lets the native window path distinguish:

```text
never attempted
fully applied
committed then rolled back
recovery still required
```

rather than collapsing all cases into a Boolean or no return value. The type
is supported; the procedure that produces it is internal (see below).

## Public enums

| Enum | Used by |
|---|---|
| `DP_ClockMode` | Clock-mode setter and getter |
| `DP_SizeMode` | Size-mode setter and getter |
| `DP_WriteAction` | Write-back result and action identification |

<!-- /public-surface:supported -->

A normal host usually needs only:

```vb
DP_Start
DP_Show
DP_Close
DP_Stop
```

plus optional:

```vb
M_Settings_SetNamespace
```

before `DP_Start`.

## Callbacks

These procedures are `Public` because Excel or RibbonX resolves them by name.
Their names are fixed; host code should call `DP_Show` instead.

<!-- public-surface:callback -->

| Callback | Resolved by |
|---|---|
| `Ribbon_ShowPicker` | Ribbon **Date / Time Picker** button `onAction` |
| `Ribbon_Today` | Ribbon **Insert Today** menu item `onAction` |
| `Ribbon_Now` | Ribbon **Insert Now** menu item `onAction` |
| `Ribbon_Reset` | Ribbon **Reset** button `onAction` |
| `Ribbon_Demo` | Ribbon **Demo** button `onAction` |
| `DP_Click` | Right-click entry and in-grid icon `OnAction` |
| `DP_OpenForActiveCell` | `Ctrl + Shift + D` through `Application.OnKey` |
| `M_Timer_Tick` | Live clock through `Application.OnTime` |

<!-- /public-surface:callback -->

Ribbon layout belongs in:

```text
src/ribbon/customUI.xml
```

Callbacks should stay thin and delegate to the normal DatePicker API.

## Internal surface — not supported API

Everything else that is `Public` is classified `internal`: helpers shared with
the picker form and classes, global state, constants, decision helpers, test
seams and the `<Name>_Impl` procedures behind the facade. All of it lives in
`M_DP_Core` and the `M_DP_*` service modules, which use `Option Private Module`:
other VBA projects and the Alt+F8 macro dialog do not see it. It is `Public` only so the form, the
classes and the regression harness in the same project can reach it.

### Maintenance helpers

```text
M_Picker_EnsureManager
M_ContextMenu_Update
M_KeyboardShortcut_Update
```

The [recovery guide](#-recovery-guide) uses them by hand. They are internal, not
supported API.

`M_Picker_EnsureManager` preserves the caller's event state without changing it.
Since [#55](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/55) it is no
longer listed in Alt+F8; run it from the Immediate window of the project that
holds the DatePicker.

`M_WriteBack_Apply` and `M_Window_RemoveTitleBar` are internal too: hosts write
through `DP_FillTableColumn`, `DP_Today` or `DP_Now`, and only the picker form
restyles its window.

### Internal test seams

Some procedures are `Public` solely so the regression harness can reach them.
They follow the `<Area>_Test_*` naming pattern:

```text
M_Lease_Test_*        ClearOwnerToken, SilenceRefusalReport, RefusalReportCount
M_Lifecycle_Test_*    fault arming, reset and the Last* trace accessors (15)
M_Timer_Test_*        ArmScheduleFault, LastRegistration, IsUnresolved,
                      IsRunning, ExpireRegistration, Reset
M_WriteBack_Test_SetFaultInjection
M_Window_Test_SetFaultInjection
M_Window_Test_SkipDirectLookup
M_SettingsPanel_Test_ArmSaveFault
M_ModalPick_Test_*    SetProbe, Form
```

They may change or disappear without notice. Do not call them from host code.

### Facade and implementation

`M_DatePicker` is the stable facade. It declares the supported enums and types
and one thin wrapper for each supported procedure and callback; each wrapper
calls the matching `<Name>_Impl` procedure in the private module that owns it
and nothing else.
Errors reach the caller unchanged, with the same error source as before.

Internal code never calls the facade: it calls the `_Impl` procedures, and only
the callback names registered with Excel point back at the facade.
`tools/check_public_surface.py` enforces both rules.

The Alt+F8 dialog therefore lists only the facade's parameterless procedures:
the supported commands such as `DP_Start`, `DP_Show` and `DP_Today`, and the three
by-name callbacks `DP_Click`, `DP_OpenForActiveCell` and `M_Timer_Tick`, which
Excel needs in a non-private module. The Ribbon callbacks take a control
argument, so the dialog does not list them.

[#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24) split the
former `M_DP_Core` into private responsibility modules without changing the facade.
[#56](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/56) moved the first
four out: `M_DP_Captions`, `M_DP_DatePolicy`, `M_DP_MacroNames` and
`M_DP_Window`, which owns every production Windows API declaration.
[#57](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/57) moved the
application-wide integrations: `M_DP_Timer`, `M_DP_ContextMenu`,
`M_DP_Keyboard`, `M_DP_GridIcon` and `M_DP_GridIconAsset`. Each owns its state
and verifies its own teardown; the facade's `M_Timer_Tick` and
`M_GridIcon_PurgeAll` delegate to `M_DP_Timer` and `M_DP_GridIcon`.
[#58](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/58) moved
settings to `M_DP_Settings` and the write engine to `M_DP_WriteBack`; the
facade's `M_Settings_*` procedures and `DP_FillTableColumn` delegate there.
[#59](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/59) moved the
provider lease to `M_DP_Lease` (which keeps its entries in `M_DP_Registry`
since `v1.4.0`), the runtime manager and lifecycle to
`M_DP_Runtime`, the picker commands to `M_DP_Picker` and the form bridge to
`M_DP_FormBridge`. Every entry path passes the one admission check,
`M_Lease_EnsureAdmitted`. Only `M_DP_Lease` writes the lease token, and other
modules change the initial and selected-date state only through
`M_FormBridge_SetInitialDate` and `M_FormBridge_SetSelectedDate`. `M_DP_Core`
keeps the Ribbon callbacks, the demo-sheet operations and the shared
constants.
[#60](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/60) moved the
rules the form ran in its code-behind to `M_DP_DateGrid`, `M_DP_FormKeys`,
`M_DP_FormLayout` and `M_DP_SettingsPanel`, and the weekday captions to
`M_DP_Captions`. The form owns every control and runs the commands those
modules return; none of them holds a control or a hook.
[#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24) then removed
the dependency cycles between the private modules. The shared constants and the
two lookups every layer needs moved to the leaf module `M_DP_Shared`, and the
setting setters moved to `M_DP_SettingsApply`, which stores, persists and
refreshes the integrations. `M_DP_Settings` owns the settings state and is the
only module that writes it, through `M_Settings_Store*`; it calls no
integration. `M_DP_Core` keeps the Ribbon callbacks and the demo-sheet
operations.
[#328](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/328) added
`M_DP_ModalPick` for `DP_TryPickDate`. It shows a second instance of the form,
so a picker that is open keeps its own, and the picker commands hand the choice
to it instead of the write engine.

### Module dependency rules

- The private standard modules form an acyclic graph: no module reaches itself
  through the modules it names.
- A private module names only the facade's enums, enum members and types, never
  a facade procedure.
- A public module variable is written only by the module that declares it;
  other components read it and change it through that module's procedures.
- Forms, classes and the add-in's `ThisWorkbook` are the UI and event layer:
  they call the modules and are called back, so they stay outside the graph.

`tools/check_module_deps.py` enforces these rules.

---


## 🧭 Event-state contract

Normal DatePicker entry points preserve the caller's:

```vb
Application.EnableEvents
```

state.

That includes normal bootstrap/show paths such as:

```text
DP_Start
DP_Show
DP_Preload
M_Picker_EnsureManager
```

The explicit exception is:

```vb
DP_RepairRuntime
```

which is the recovery operation that may deliberately re-enable events.

> [!IMPORTANT]
> If your own transaction requires `Application.EnableEvents = False`, normal
> DatePicker entry points may be used without silently turning events back on.
> Do not call `DP_RepairRuntime` inside that transaction unless re-enabling events
> is intended.

`DP_WriteResult.EventsDisabledByCaller` records the event state observed on entry to a write-back operation.

---

<a id="architecture"></a>

# 🏗️ Architecture

```mermaid
flowchart TD
    EXCEL[Excel Workbook / Worksheet]
    MANAGER[cDatePickerManager<br/>Application events and lifecycle]
    FACADE[M_DatePicker<br/>stable facade: supported API and callbacks]
    CORE[M_DP_Core<br/>Ribbon callbacks and demo sheet]
    RUNTIME[M_DP_Runtime · M_DP_Lease · M_DP_Registry<br/>runtime lifecycle and provider lease]
    PICKER[M_DP_Picker · M_DP_FormBridge · M_DP_ModalPick<br/>picker commands, form bridge and modal pick]
    STATE[M_DP_Settings · M_DP_SettingsApply · M_DP_WriteBack<br/>settings, setters and write engine]
    SHARED[M_DP_Shared<br/>shared constants and lookups]
    SERVICES[M_DP_Captions · M_DP_DatePolicy<br/>M_DP_MacroNames · M_DP_Window]
    INTEGRATIONS[M_DP_Timer · M_DP_ContextMenu · M_DP_Keyboard<br/>M_DP_GridIcon · M_DP_GridIconAsset]
    FORM[UF_DatePicker<br/>runtime UI and interaction]
    FORMSERVICES[M_DP_DateGrid · M_DP_FormKeys<br/>M_DP_FormLayout · M_DP_SettingsPanel]
    HOOKS[cDatePickerLabelHook · cDatePickerKeyHook<br/>runtime label and key events]
    SETTINGS[Registry-backed settings<br/>optional namespace]
    SURFACES[Excel shared surfaces<br/>OnKey · CommandBars · Shapes · OnTime]
    LEASE[Provider list of the Excel process<br/>one entry for each running copy]
    WINAPI[Optional Windows UI layer]

    EXCEL --> MANAGER
    EXCEL --> FACADE
    FACADE --> CORE
    FACADE --> RUNTIME
    FACADE --> PICKER
    CORE --> RUNTIME
    CORE --> PICKER
    MANAGER --> PICKER
    PICKER --> RUNTIME
    PICKER --> SERVICES
    PICKER --> STATE
    FACADE --> STATE
    RUNTIME --> INTEGRATIONS
    FACADE --> INTEGRATIONS
    FORM --> SERVICES
    FORM --> FORMSERVICES
    FORMSERVICES --> STATE
    FORMSERVICES --> INTEGRATIONS
    PICKER --> FORM
    FORM --> HOOKS
    HOOKS --> FORM
    STATE --> SETTINGS
    INTEGRATIONS --> SURFACES
    RUNTIME --> LEASE
    SERVICES --> WINAPI
    STATE --> INTEGRATIONS
    STATE --> SHARED
    SERVICES --> SHARED
    INTEGRATIONS --> SHARED
```

## Component responsibilities

| Component | Responsibility |
|---|---|
| `M_DatePicker.bas` | Stable facade: supported enums and types, supported API wrappers, Ribbon and other Excel callbacks |
| `M_DP_Core.bas` | Private implementation: Ribbon callbacks and demo-sheet operations |
| `M_DP_Shared.bas` | Private leaf module: year range, shortcut text, theme colors and form name, the WinAPI availability check and the loaded-form lookup |
| `M_DP_Captions.bas` | Private: month and date captions, fixed-English month names |
| `M_DP_DatePolicy.bas` | Private: date selectability and the optional holiday callback |
| `M_DP_MacroNames.bas` | Private: workbook-qualified callback names and their cache |
| `M_DP_Window.bas` | Private: Windows API declarations, platform predicates, native form styling, drag and positioning |
| `M_DP_Timer.bas` | Private: live footer clock through `Application.OnTime` |
| `M_DP_ContextMenu.bas` | Private: the right-click menu entry |
| `M_DP_Keyboard.bas` | Private: the Ctrl+Shift+D shortcut through `Application.OnKey` |
| `M_DP_GridIcon.bas` | Private: the in-grid icon shape, its placement and ownership |
| `M_DP_GridIconAsset.bas` | Private: the embedded icon image and its temporary file |
| `M_DP_Settings.bas` | Private: settings state and its only writer (`M_Settings_Store*`), defaults, persistence namespace, registry load and save, parsing and validation |
| `M_DP_SettingsApply.bas` | Private: the setting setters: validate, store, persist, then refresh the form and the integrations |
| `M_DP_WriteBack.bas` | Private: write-back engine: target resolution, table-column fill, range population and outcome accounting |
| `M_DP_Registry.bas` | Private: the list of copies running in the Excel process, and the marker that earlier releases read |
| `M_DP_Lease.bas` | Private: the runtime lease, entry-point admission, which copy serves a workbook, and refusal reports |
| `M_DP_Runtime.bas` | Private: the runtime manager, start, stop, repair and the verified lifecycle cleanup |
| `M_DP_Picker.bas` | Private: preload, show, close and hide, calendar selection, Today and Now |
| `M_DP_FormBridge.bas` | Private: initial and selected-date state, form refresh and unload, label action registry |
| `M_DP_ModalPick.bas` | Private: the modal picker of `DP_TryPickDate`: initial value, second form instance, choice and time |
| `M_DP_DateGrid.bas` | Private: display-month range and shifts, first visible date, highlighted date and day-cell state |
| `M_DP_FormKeys.bas` | Private: maps a key, its modifiers and the open panels to one form command |
| `M_DP_FormLayout.bas` | Private: calendar-grid constants, grid width and bottom, and the grid-constant check |
| `M_DP_SettingsPanel.bas` | Private: settings-panel save: first-day choice, commit with rollback, integration refresh |
| `cDatePickerManager.cls` | Application-level Excel events, selection refresh, workbook/worksheet lifecycle orchestration |
| `UF_DatePicker.frm/.frx` | Picker UI, modeless on the worksheet and modal for `DP_TryPickDate`: calendar rendering, settings overlay, keyboard interaction, footer actions |
| `cDatePickerLabelHook.cls` | `WithEvents` routing for runtime-created MSForms labels; checks click bindings at initialization |
| `cDatePickerKeyHook.cls` | `WithEvents` routing of the keys pressed in the settings controls and the panels to the form |
| `customUI.xml` | Optional RibbonX layout, with its relationship part and images |
| `M_cDP_Test*.bas` | Regression harness: the runner `M_cDP_Test`, the run engine `M_cDP_TestSupport` and eight suite modules; needs the production source only |
| `M_DP_DEMO.bas` | Source-built demo workbook/worksheet: composes the demo from the builder modules |
| `M_DEMO_*.bas` | Private demo builder: sheet template (`M_DEMO_BUILDER`), fast-mode transaction (`M_DEMO_FASTMODE`), formatting (`M_DEMO_FORMAT`), tables (`M_DEMO_TABLE`), buttons (`M_DEMO_BUTTONS`) |
| `M_DEMO_TEST.bas` | Demo-builder regression suites, run by the harness when imported |

The manager, form and label hooks are deliberately separated so that high-frequency worksheet event handling does not become entangled with calendar rendering or dynamic label plumbing.

---

## 🪟 Borderless window hardening

The optional Windows styling path removes the native UserForm title bar while preserving a draggable custom header experience.

In `v1.2.0`, title-bar removal is treated as a transaction:

```text
read original style
    ↓
commit target style
    ↓
refresh non-client frame
    ↓
redraw
```

If a post-commit native step fails:

```text
rollback original style
```

is attempted.

The outcome is represented by `DP_WindowStyleResult`.

Critical invariant, once the style change has committed (`Committed=True`):

```text
Applied=True
or
RolledBack=True
or
RecoveryRequired=True
```

A result that was never attempted, or that failed before committing, has all
three `False` and needs no recovery.

Since `v1.2.1` the component no longer treats a partially committed native style as a successful borderless window. Through `v1.2.0` the `RecoveryRequired` outcome was produced and then discarded at both call sites ([#47](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/47)).

From `v1.2.1`, `RecoveryRequired=True` is terminal for that form load. The failed step and the last API error are recorded, and the picker fails rather than presenting a window whose style is neither fully applied nor rolled back. A subsequent load is unaffected.

WinAPI styling is optional. The runtime-provider lease is not: it keeps its list with two Windows API calls that do not depend on the WinAPI setting, so it remains available when WinAPI styling is disabled.

---

## 🖼️ In-grid activation

<p align="center">
  <img width="72%"
       alt="VBA Date / Time Picker in-grid icon"
       src="assets/datepicker-ingrid.png">
</p>

The in-grid icon is a worksheet `Shape` positioned next to eligible cells.

High-frequency selection changes favor:

```text
show
move
hide
reuse
```

rather than destroy/recreate.

Hard lifecycle boundaries can remove or purge icons.

Tracked-shape liveness is verified before use, so deleting the underlying sheet/shape does not leave a stale VBA object reference masquerading as a live icon.

### Protected sheets

The icon may not be available when worksheet protection blocks drawing objects.

A host that needs the icon under protection should configure protection consistently with its own policy, for example:

```vb
DrawingObjects:=False
UserInterfaceOnly:=True
```

`UserInterfaceOnly:=True` is not persisted by Excel across sessions and normally needs to be re-applied after reopen.

---

<a id="regression-testing"></a>

# ✅ Regression testing

Optional regression modules, all ten imported together:

```text
test/M_cDP_Test.bas              runner: the macros and the Application.Run callbacks
test/M_cDP_TestSupport.bas       run engine, suite registry, results, shared helpers
test/M_cDP_TestSettings.bas      environment, settings, policy and caption suites
test/M_cDP_TestUI.bas            grid, form, settings panel, selection and UI smoke suites
test/M_cDP_TestWriteBack.bas     write-back suites
test/M_cDP_TestRuntime.bas       manager, lifecycle, lease, timer and pre-create suites
test/M_cDP_TestIntegrations.bas  grid icon, context menu, double-click, Ribbon and callback suites
test/M_cDP_TestWindow.bas        Application state and window suites
test/M_cDP_TestCoexistence.bas   real copies of the DatePicker, side by side
test/M_cDP_TestModalPick.bas     the modal picker that returns a date
```

They need the production source only. Every module except `M_cDP_Test` is
`Option Private Module`, so the macro list (Alt+F8) shows only the runners
below. The demo-builder suites, `DemoFastMode`
and `DemoBuilder`, are in a separate module that needs the harness and the
six `demo/` modules:

```text
demo/test/M_DEMO_TEST.bas
```

The harness runs them when that module is imported. Without it, the run
records "Demo suites not run" and dispatches two suites fewer. Both release
packages include it.

Primary runners:

```vb
TST_DP_RunAll
TST_DP_RunAll_WithUISmoke
```

Run chosen suites on their own, with the same setup and teardown, from the
Immediate window:

```vb
TST_DP_RunSuites "WriteBack, AreaWriteBack"
```

The suite names, their order and their kind (core, demo, UI smoke) are the
registrations in `TST_DP_SuiteRegistry` of `M_cDP_TestSupport`. An unknown or
empty selection is recorded as a failure. A selective run is a diagnostic,
not release evidence.

Save the workbook with its macros before a run. The `TwoProviders` suite opens
three copies of it in the same Excel session, selects cells in them and closes
them again; in a workbook that was never saved it records a failure.

The `ModalPick` suite opens the modal picker about twenty times and answers it
by itself. One check uses a form in a temporary workbook, for which Excel must
trust access to the VBA project object model; without it the suite records that
this check did not run.

Environment probe:

```vb
TST_DP_ReportEnvironment
```

## Run states

A run reports exactly one of:

```text
PASS
FAIL
FAIL_CLEANUP
FAIL_DIRTY_START
INCOMPLETE_SKIPPED
```

### What `PASS` means

`PASS` is intentionally stronger than:

```text
all assertions that happened to run passed
```

A valid pass means:

```text
clean preflight
+
mandatory suites completed
+
assertions passed
+
required cleanup succeeded
+
observable final state verified
```

A previous aborted run is not silently ignored.

The harness uses both:

```text
module-state evidence
leftover TST_DP_SCRATCH worksheet
```

because a VBA project reset destroys module variables but does not delete a worksheet.

## Scratch-sheet setup

Excel was observed once reporting `1004` from `Worksheets.Add` after the new worksheet had already been created.

The harness therefore treats scratch-sheet creation transactionally:

```text
Add succeeds
    → normal path

Add reports failure + exactly one new worksheet exists
    → identify by object identity
    → validate candidate
    → adopt only if fully usable

zero new worksheets
    → fail loudly

multiple new worksheets
    → ambiguous ownership
    → delete nothing
    → fail loudly
```

It does not blindly retry `Worksheets.Add`.

## Latest recorded regression figures

```text
add-in, standard:       Passed=1402 of 1402; Failed=0; CleanupFailures=0
add-in, with UI smoke:  Passed=1405 of 1405; Failed=0; CleanupFailures=0
demo, standard:         Passed=1406 of 1406; Failed=0; CleanupFailures=0
demo, with UI smoke:    Passed=1409 of 1409; Failed=0; CleanupFailures=0
```

These are the **`v1.3.0` release figures**, recorded inside both packages at the
tag target
[`af3604b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/af3604bda031dd06b10f246b6ec9392cd8fe7994)
(40 standard suites, 41 with UI smoke; [#219](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/219)). The current source
registers more suites, so these are not its totals; release tooling counts them
from the registrations in `TST_DP_SuiteRegistry` rather than from this page. The
`v1.4.0` totals are measured at its release certification
([#220](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/220)).

For `v1.2.3` both packages recorded 980 standard and 983 with UI smoke (32 and 33
suites; [#122](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/122)).

For `v1.2.2` the pack recorded 879 standard and 882 with UI smoke (28 and 29
suites) on the development host; the
[published v1.2.2 Release](https://github.com/danielep71/VBA-DATETIMEPICKER/releases/tag/v1.2.2)
reports the same totals for both generated hosts at `4d5b041`.

> [!IMPORTANT]
> Tests manipulate real Excel state: worksheets, settings, application flags,
> context-menu entries, keyboard registration, shapes and optional native UI.
> Run them in a controlled workbook/session.

---

## 🧪 Demo workbook

<p align="center">
  <img width="100%"
       alt="Date / Time Picker demo worksheet: Try it first steps, colour legend, single-cell, format, multi-cell and Excel Table scenarios, the Fill Table Column button with its caption, and the Technical Notes band"
       src="assets/datepicker-demosheet.png">
</p>

The demo is generated from source and includes practical scenarios for:

- empty date-formatted cells;
- pre-filled dates and date-times;
- non-date text;
- formulas returning dates;
- common date/datetime display formats;
- multi-cell write-back;
- Excel Table behavior;
- explicit table-column fill;
- protected-sheet guidance;
- right-click, keyboard, Ribbon and in-grid access.

The key table demonstration is deliberate:

```text
pick a date in one Expiry Date cell
    → that cell changes

click Fill Table Column
    → whole column is proposed explicitly
    → scope is confirmed before write
```

---

## 📦 Repository structure

```text
VBA-DATETIMEPICKER/
├─ .github/
├─ assets/
│  ├─ datepicker-home2.png
│  ├─ datepicker-main.png
│  ├─ datepicker-settings.png
│  ├─ datepicker-ingrid.png
│  ├─ datepicker-monthnavigation.png
│  ├─ datepicker-yearnavigation.png
│  ├─ datepicker-demosheet.png
│  ├─ social-preview.svg
│  ├─ social-preview.png
│  └─ README.md
├─ demo/
│  ├─ M_DEMO_BUILDER.bas
│  ├─ M_DEMO_BUTTONS.bas
│  ├─ M_DEMO_FASTMODE.bas
│  ├─ M_DEMO_FORMAT.bas
│  ├─ M_DEMO_TABLE.bas
│  ├─ M_DP_DEMO.bas
│  └─ test/
│     └─ M_DEMO_TEST.bas   (demo regression suites; needs test/ and demo/)
├─ dist/
│  └─ README.md
├─ docs/
│  ├─ ACCESSIBILITY.md
│  ├─ BUG_REPORT_DETAILS.md
│  ├─ FEATURE_REQUEST_DETAILS.md
│  ├─ PROVIDER_COEXISTENCE_DESIGN.md
│  ├─ RELEASE_CERTIFICATION_TEMPLATE.md
│  └─ USER_MANUAL.md
├─ src/
│  ├─ addin/
│  │  └─ ThisWorkbook.cls   (add-in workbook code; copied in by tools/Build-Addin, not imported)
│  ├─ starter/
│  │  └─ ThisWorkbook.cls   (starter workbook code; copied in by tools/Build-Starter, not imported)
│  ├─ classes/
│  │  ├─ cDatePickerManager.cls
│  │  ├─ cDatePickerLabelHook.cls
│  │  └─ cDatePickerKeyHook.cls
│  ├─ forms/
│  │  ├─ UF_DatePicker.frm
│  │  └─ UF_DatePicker.frx
│  ├─ modules/
│  │  ├─ M_DatePicker.bas   (stable facade)
│  │  ├─ M_DP_Core.bas      (private: Ribbon and demo sheet)
│  │  ├─ M_DP_Shared.bas    (private: shared constants and lookups)
│  │  ├─ M_DP_Captions.bas  (private: captions)
│  │  ├─ M_DP_DatePolicy.bas (private: selectability and holidays)
│  │  ├─ M_DP_MacroNames.bas (private: qualified callback names)
│  │  ├─ M_DP_Window.bas    (private: Windows API and native window)
│  │  ├─ M_DP_Timer.bas     (private: live clock)
│  │  ├─ M_DP_ContextMenu.bas (private: right-click entry)
│  │  ├─ M_DP_Keyboard.bas  (private: keyboard shortcut)
│  │  ├─ M_DP_GridIcon.bas  (private: in-grid icon)
│  │  ├─ M_DP_GridIconAsset.bas (private: embedded icon image)
│  │  ├─ M_DP_Settings.bas  (private: settings state)
│  │  ├─ M_DP_SettingsApply.bas (private: setting setters)
│  │  ├─ M_DP_WriteBack.bas (private: write engine)
│  │  ├─ M_DP_Registry.bas  (private: list of running copies)
│  │  ├─ M_DP_Lease.bas     (private: provider lease)
│  │  ├─ M_DP_Runtime.bas   (private: runtime lifecycle)
│  │  ├─ M_DP_Picker.bas    (private: picker commands)
│  │  ├─ M_DP_FormBridge.bas (private: form bridge)
│  │  ├─ M_DP_ModalPick.bas (private: modal pick for DP_TryPickDate)
│  │  ├─ M_DP_DateGrid.bas  (private: calendar-grid dates)
│  │  ├─ M_DP_FormKeys.bas  (private: form key commands)
│  │  ├─ M_DP_FormLayout.bas (private: calendar-grid geometry)
│  │  └─ M_DP_SettingsPanel.bas (private: settings-panel save)
│  ├─ public-surface.json   (classified public surface; checked by tools/check_public_surface.py)
│  └─ ribbon/
│     ├─ customUI.xml
│     ├─ _rels/customUI.xml.rels
│     └─ images/ (dp_show_picker, dp_reset, dp_demo, dp_today, dp_now; drawn by tools/build_ribbon_icons.py)
├─ test/
│  ├─ M_cDP_Test.bas            (runner)
│  └─ M_cDP_Test*.bas           (run engine and suite modules)
├─ tools/
│  ├─ README.md
│  ├─ check.py
│  └─ check_*.py gates and advisory checkers, test_*.py, vba-projects.json, lint requirements, helpers
├─ .editorconfig
├─ .gitattributes
├─ .gitignore
├─ .nojekyll
├─ CHANGELOG.md
├─ CODE_OF_CONDUCT.md
├─ CONTRIBUTING.md
├─ INSTALLATION.md
├─ LICENSE
├─ NOTICE
├─ README.md
├─ RELEASING.md
├─ SECURITY.md
├─ VERSION
├─ index.html
└─ pyproject.toml
```

The repository intentionally keeps source reviewable. Generated demo binaries belong in Releases rather than as opaque versioned workbook changes.

---

<a id="requirements"></a>

# 💻 Requirements

- Microsoft Excel desktop for Windows;
- VBA / macro-enabled workbook or Excel add-in host;
- Office 32-bit or 64-bit;
- MSForms/UserForms support;
- macro execution permitted by the host policy.

Optional Windows styling additionally requires the WinAPI calls used by the project to be permitted.

No third-party DLL, package manager, COM component or external runtime is required.

---

## 🔒 Contracts added in `v1.2.2`

These are the behavioral contracts `v1.2.2` adds. They are
development-host verified. Their packaged `.xlam` manual matrices were not run
for `v1.2.2`; [#63](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/63) was administratively closed with that gap accepted as a disclosed limitation, so the release is not represented as having completed the full certification contract.

### Grid-icon shape ownership

The shape name selects candidates; it never proves ownership. A shape is treated
as DatePicker-owned only when it carries the canonical or pending grid-icon name
**and** a recognized marker in `AlternativeText`:

```text
DatePicker Grid Entry Point                                        v0, legacy
DatePicker Grid Entry Point | dp-owner-v1=<provider-token>         v1
```

The `v1` token must parse under an exact grammar:

```text
\d{14}-\d{8}-[0-9A-F]{1,8}
```

that is, a 14-digit timestamp, an 8-digit fractional component and 1 to 8
uppercase hexadecimal characters, separated by hyphens. A blank marker, a token
that does not match that grammar, an unknown schema, or
an unreadable shape all fail closed: the shape is never moved, resized, rebound,
re-marked or deleted. An icon left behind by a crashed provider — legacy `v0`, or
`v1` carrying another provider's token — is reclaimable. Creation fails closed
too: if a foreign shape holds the canonical name, no icon is created over it
([#53](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/53)).

From `v1.4.0` the token also says which copy the icon belongs to. A copy may
always delete its own icon; it deletes another DatePicker icon only when no
running copy has that token
([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)).

### Live-clock registration

Every tick is scheduled with an explicit delivery window:

```text
LatestTime = EarliestTime + 30 seconds
```

Cancellation matches the exact `EarliestTime` and `Procedure` that were
scheduled. The qualified callback name is therefore used in two distinct roles:
the **stored** qualification retained from the original registration is what a
cancellation or retry must match, while a **freshly resolved** qualification is
used only when scheduling something new. Cancelling with a freshly resolved name
would silently fail to match a registration made under the old one.

A cancellation that fails retains that exact registration as unresolved rather
than forgetting it, and refuses a restart until one of three drains clears it:
the stale callback arriving, a retry cancellation against the retained identity
succeeding, or the retained `LatestTime` passing.

The bounded window means a tick that misses it is dropped rather than delayed,
which ends the chain. Recovery is opportunistic, not a watchdog: the next
activation of the picker form reaches the health check through
`M_Timer_EnsureHealthy(EntryPoint)`, the single health-only bridge, which
replaces an expired registration exactly once and does nothing else — it never
stops the timer, reapplies the clock mode or touches the form. A healthy
registration inside its window produces no scheduling call at all
([#27](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/27)).

### Lifecycle transaction

Shutdown attempts every cleanup step even after one fails, records each outcome,
and releases the provider lease **last** — only once critical cleanup is proven
clean. A lease release that cannot be verified retains the local ownership
token rather than discarding it, so a later retry still holds the proof it needs.

Startup is deliberately asymmetric. A **fresh** start that fails rolls back
everything it did and releases the lease it acquired. A **repeated** start into a
runtime that already owned the lease preserves that runtime instead, because
rolling back would dismantle something already serving the user, and it never
releases a lease that pre-existed the call.

`DP_RepairRuntime` never releases the lease — repair means the same provider
continues to own the session — and it is the one documented exception to
preserving the caller's event state: it leaves `Application.EnableEvents` `True`
on purpose, because a caller that left it `False` is the condition being
repaired. Force-releasing a lease remains an explicit operator action
([#50](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/50)).

### Demo fast mode

Entry captures `ScreenUpdating`, `EnableEvents`, `DisplayAlerts` and
`Calculation` before the first mutation, and rolls back everything it applied if
it fails partway. Exit attempts every restoration independently, so one failure
cannot abandon the rest.

A demo sheet that was successfully constructed is reported as a **failed
operation** if Application state could not be restored. The sheet may remain
visible and correct; that does not outweigh leaving Excel with
`EnableEvents=False`, `Calculation=Manual` or alerts suppressed
([#52](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/52)).

### Ribbon demo toggle

The command decides from the sheet's state *before* it ensures the sheet exists:

```text
absent                      create, show and activate
existing and visible        hide
existing and hidden         show and activate
```

`xlSheetHidden` and `xlSheetVeryHidden` are the same pre-existing state for this
decision. Host resolution is unchanged — the demo sheet is still resolved by the
policy recorded under
[#23](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/23)
([#64](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/64)).

---

## ⚠️ Known limitations and boundaries

### Several copies in one session

Copies from `v1.4.0` on run together
([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14)); see
[Several copies in one Excel process](#-several-copies-in-one-excel-process).
Three limits remain:

- a copy removes its right-click entry when you leave the window
  ([#356](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/356)). If a macro adds a
  workbook while `Application.EnableEvents` is off, Excel copies the entry into
  it and the copy stays until you right-click a cell there or Excel closes;
- after a VBA reset a copy knows its icon and entry again only when its code
  runs, so two entries can be visible until then;
- if other code replaces the `Ctrl + Shift + D` binding, no copy notices it.

### Mixed-version sessions are not protected

A copy at `v1.3.0` or earlier must run alone; see
[Mixed-version boundary](#mixed-version-boundary). A pre-`v1.2.0` copy does not
know the provider-lease protocol at all.

Do not assume:

```text
new embedded copy + old .xlam
```

is protected from interference.

### `Application.OnKey` cannot restore an unknown predecessor

While `Ctrl + Shift + D` is enabled (the default), it may displace another application-wide assignment. Excel does not expose the previous binding, so the DatePicker cannot restore it later. Turn the shortcut off with `M_Settings_SetEnableKeyboardShortcut False` if another tool owns that key.

### Default settings scope is user-global

Without `M_Settings_SetNamespace`, deployments share:

```text
VBA_DATETIMEPICKER
```

under the current Windows user's VBA settings registry.

Use an explicit stable namespace when independent deployments require independent persisted configuration.

### In-grid icon depends on worksheet Shape permissions

Protected sheets can prevent the icon from appearing even when the target cell itself is unlocked.

### Windows-first UI

The project is designed and documented for Excel desktop on Windows. Optional borderless styling and mouse/window helpers use Windows APIs.

### Right-click entry missing after Excel starts

Loaded from Excel's **At startup, open all files in** folder, the add-in starts
its runtime, but its right-click entry can be gone from the cell menu by the
first right-click: on the affected host it was no longer on any `Cell` command
bar, and the provider lease bar was gone too, although `DP_Start` had succeeded
([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113)). The likely cause was found
later ([#356](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/356)): Excel keeps
one set of command bars per workbook window, so the entry and the lease were
there in the window where the add-in had started and missing in another one. The
startup-folder case itself was not run again.

From `v1.2.3` the add-in restores a missing entry, and reclaims its lease if it
is free, when you right-click a cell, before the menu opens. Closing Excel no
longer shows "another copy is already active" in that situation. In `v1.2.2`, turn the right-click setting off and on
again, or run `M_ContextMenu_Update` once from the Immediate window with
`Application.Run "'<add-in file name>'!M_ContextMenu_Update"`. If the runtime did
not start at all, use `DP_Start`; in `v1.2.3` the Ribbon **Reset** command also
starts it.

From `v1.4.0` each entry records which copy of the DatePicker added it. The
running copy removes entries left by a copy that was closed or reset, and
`M_ContextMenu_Update` adds an entry only in the copy that serves the active
workbook.
Excel keeps one set of right-click menus per window and gives a new workbook a
copy of the ones in front. The entry is therefore added when you right-click a
cell and removed when you leave the window, so none stays behind when the
DatePicker closes ([#356](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/356)).
Before `v1.4.0` an entry could stay in another open workbook; clicking it after
the DatePicker had closed made Excel open its workbook again.

### "Another copy is already active" with one copy, before `v1.4.0`

In `v1.3.0` a right-click in a workbook that was already open when the picker
started can make the only copy refuse itself in the other workbooks: it takes its
own earlier lease for the lease of another copy. The cause is the one described
above, one set of command bars per window
([#356](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/356)). Restart Excel to
clear it, and open the picker before the other workbooks to avoid it. From
`v1.4.0` the lease is the same in every window and this does not happen.

### Accessibility / DPI

From `v1.4.0` every command of the picker has a key and the text stays readable in
Windows High Contrast, where the picker keeps its own colors. Screen readers are
not supported: MSForms labels never take the focus and have no accessible name.
Display scales and High Contrast are checked by hand.
[docs/ACCESSIBILITY.md](docs/ACCESSIBILITY.md) has the supported matrix, the
limits and the record of what was checked
([#29](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/29)).

### Release evidence is procedural, not automated

No CI runs the regression pack — the workflows run static checks, CodeQL, Ribbon-resource, label and link checks, release-evidence validation and repository analytics, never Excel ([#15](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/15)). Artifact hashes establish file identity, not cryptographic source-to-binary provenance ([#16](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/16)). The `Public` surface is larger than the supported API; from `v1.3.0` [`src/public-surface.json`](src/public-surface.json) classifies every public declaration, and CI refuses a change that does not update it ([#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25)).

### Certification environment

`v1.2.1` certification and the `v1.2.2` release runs were performed on a developer workstation with other add-ins loaded in the same Excel process, not in a clean VM. The `v1.2.2` runs used Excel for Microsoft 365 Version 2608 (Build 16.0.20326.20072, 64-bit) on Windows 11 Enterprise 25H2 (build 26200.9457); no 32-bit run is recorded.

The `v1.3.0` packages were certified on Excel 16.0.20625.20254 (64-bit) and Windows 11 Enterprise (build 26200), with one monitor at 100% scaling. No 32-bit run and no manual check matrix is recorded for that release either; its [release notes](https://github.com/danielep71/VBA-DATETIMEPICKER/releases/tag/v1.3.0) list them as accepted gaps.

---

## 🆘 Recovery guide

| Symptom | Recommended action |
|---|---|
| Picker not reacting to selection changes | Check `Application.EnableEvents`; use `DP_Start` or explicit `DP_RepairRuntime` if repair is intended |
| Runtime state appears damaged | `DP_RepairRuntime` |
| Refused after a VBA reset or after another copy closed | From `v1.4.0` both recover by themselves. If the refusal stays, restart Excel; or `DP_ForceReleaseProviderLease` only when no other provider is alive |
| Grid icon remains | `M_GridIcon_PurgeAll` |
| Right-click entry missing | Check settings, then `M_ContextMenu_Update`; if the runtime never started, Ribbon **Reset** or `DP_Start` |
| Keyboard shortcut missing | Check the setting in the copy that serves the workbook, then `M_KeyboardShortcut_Update` there |
| Formula was expected to change but stayed intact | Formula protection is default; use an explicit overwrite-enabled advanced call only when intended |
| Whole Table column expected but one cell changed | Use `DP_FillTableColumn` |
| Test run refuses dirty start | Remove/resolve the predecessor's leftover state; do not treat the refusal as a test failure in current source |

---

## 📚 Documentation

The project Wiki was rewritten and reviewed for `v1.2.0`, amended in `v1.2.1` for the corrections under [#17](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/17), reconciled for `v1.2.2`, and given a targeted `v1.2.3` update for [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114).

Every page is stamped with the release it applies to and its review point. For
`v1.3.0` the Wiki had a targeted update, stamped with the release commit
[`af3604b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/af3604bda031dd06b10f246b6ec9392cd8fe7994)
([#299](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/299)).

For `v1.4.0` the Wiki is reviewed against the frozen candidate and published
with the GitHub Release ([#220](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/220)). Until then its pages describe
`v1.3.0`: they do not cover several copies in one Excel session,
`DP_TryPickDate`, the double-click, the new keys and the starter workbook. This
README and the source are the reference for `v1.4.0`.

The Wiki covers installation, API, manager/events, settings, testing/demo guidance, WinAPI behavior, Ribbon integration and deployment details.

| Resource | Purpose |
|---|---|
| [User manual](docs/USER_MANUAL.md) | How to use the picker in Excel, for people who are not developers; each release also publishes it as a PDF |
| [Accessibility](docs/ACCESSIBILITY.md) | Keys, High Contrast, display scales and the checks made by hand |
| [Project website](https://danielep71.github.io/VBA-DATETIMEPICKER/) | Component overview, screenshots, downloads, and getting started |
| [Wiki](https://github.com/danielep71/VBA-DATETIMEPICKER/wiki) | Extended installation, API and design documentation |
| [README.md](README.md) | High-level contract, usage, architecture and limitations |
| [CHANGELOG.md](CHANGELOG.md) | Release history and behavioral changes |
| [CONTRIBUTING.md](CONTRIBUTING.md) | Development workflow, coding rules and architecture decisions |
| [SECURITY.md](SECURITY.md) | Security reporting and safe-use guidance |
| [Regression tests](test/M_cDP_Test.bas) | Executable behavioral verification |
| [GitHub Releases](https://github.com/danielep71/VBA-DATETIMEPICKER/releases) | Published `.xlam`, demo workbook, starter workbook (from `v1.4.0`), user manual PDF and release notes |

For source changes after the recorded Wiki baseline, the branch source and README remain the immediate reference until the next Wiki verification pass.

---

<a id="release-status"></a>

# 🧭 Release status

## v1.4.0 — easy adoption and integration

In preparation: `v1.3.0` stays the latest published release until the `v1.4.0`
tag exists. A minor release:

- several copies of the DatePicker run in one Excel session, and one serves each
  workbook ([#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14));
- `DP_TryPickDate` returns a date to a macro or a UserForm
  ([#328](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/328));
- a double-click on a date cell can open the picker; off by default
  ([#99](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/99));
- every command has a key, and the picker stays readable in a dark High Contrast
  theme ([#29](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/29));
- each release publishes a starter workbook with the picker already in it
  ([#338](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/338));
- no right-click entry stays in the other open workbooks when the picker closes
  ([#356](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/356)), a form
  loaded in advance survives a selection change
  ([#243](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/243)), and the cover of
  the demo fills the window
  ([#368](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/368)).

No supported API name, signature or default changed. An embedded install imports
two new modules and one new class; see [Upgrade](INSTALLATION.md#upgrade) and
[CHANGELOG.md](CHANGELOG.md).

Release certification will be recorded in [#220](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/220).

## v1.3.0 — modular architecture

Published on 2026-12-28. A minor release. `M_DatePicker` became a thin, stable
facade over twenty-two private `M_DP_*` modules, one per responsibility
([#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24), [#55](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/55)–[#60](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/60)), and production source compiles without the demo
modules ([#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86)). `src/public-surface.json` classifies every public
declaration, and CI keeps the supported surface and the Excel-dispatched
callbacks stable ([#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25)); internal helpers no longer appear in Alt+F8. The
Ribbon **Show Picker** menu gains **Insert Today** and **Insert Now**
([#256](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/256)) and a new icon set ([#238](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/238), [#247](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/247)). The demo workbook opens on
a cover ([#312](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/312)) and its demo sheet reads as a first-run showcase
([#92](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/92)). Leaving a workbook purges only that workbook's grid icons
([#242](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/242)), and large writes with a few formulas no longer fall back to one
write per cell ([#241](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/241)). Each release from then on publishes a
`release-manifest.json`, and each package carries its build stamp
([#16](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/16)). No supported API name, signature or default changed; two demo entry
points that nothing bound or called are removed, and an embedded install imports the twenty-two new modules (see
[CHANGELOG.md](CHANGELOG.md#v1.3.0) and [INSTALLATION.md](INSTALLATION.md)).

Certified at [`af3604b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/af3604bda031dd06b10f246b6ec9392cd8fe7994),
the annotated tag target, with the six manual checks of RELEASING section 8
accepted as deviations before tagging ([#219](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/219)). The figures are
under [Latest recorded regression figures](#latest-recorded-regression-figures).

## v1.2.3 — user-facing consistency and Ribbon source

Published on 2026-11-16. A patch release. The component shows one name, **Date / Time
Picker**, on every surface ([#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88)). The Ribbon **Reset** command reports
success only from the recorded outcome of the operation it ran, and starts the
runtime when no provider holds the lease ([#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89)). The right-click entry appears
in every worksheet view, including Page Layout ([#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114)). `DP_Stop` no longer
shows the "another copy is already active" message for a copy that never
started ([#115](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/115)). A right-click restores a
missing context-menu entry, and a copy that still holds its owner token
reclaims a lease whose bar vanished, at right-click and at `DP_Stop`
([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113)). The repository now holds the complete Ribbon source as it
ships, `customUI.xml` with its relationship part and images, and CI checks it
([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90), [#91](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/91)). No supported API name, signature or default changed.

Certified at [`2563821`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/256382179652b45744d05fda9b02ed380e835504),
the annotated tag target, with the six manual matrices of RELEASING section 8
accepted as deviations before tagging ([#122](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/122)). Both packaged hosts —
the demo `.xlsm` and the `.xlam`:

```text
standard:       State=PASS; Run=980; Passed=980; Failed=0; CleanupFailures=0
with UI smoke:  State=PASS; Run=983; Passed=983; Failed=0; CleanupFailures=0
```

## v1.2.2 — lifecycle and diagnostic stabilization

`v1.2.2` is a patch release. It makes startup, shutdown, repair and lease
release transactional ([#50](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/50)),
caps diagnostic addresses per write operation
([#51](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/51)), makes demo
fast mode exception-safe ([#52](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/52)),
proves grid-icon ownership before touching a shape
([#53](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/53)), makes live-clock
scheduling observable and recoverable
([#27](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/27)), and shows the
demo sheet on the first Ribbon click
([#64](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/64)). No supported
API name, signature or default changed; the one technically public signature
change, `M_Picker_EnsureManager`, is recorded under Compatibility in
[CHANGELOG.md](CHANGELOG.md).

Published on 2026-10-01. Its annotated tag targets [`4d5b0419154c48b580c504f69629ea64efefa6d1`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/4d5b0419154c48b580c504f69629ea64efefa6d1). Both downloaded asset hashes match the Release's SHA-256 values. The Release reports both-host regression results (879/882 PASS). Issue [#63](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/63) was administratively closed on 2026-10-01 by maintainer decision with explicitly accepted deviations; this does **not** constitute full certification under [RELEASING.md](RELEASING.md), because mandatory manual matrices remain unexecuted: the manual matrices for [#50](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/50), [#27](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/27) (full real-`OnTime` reverification), [#53](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/53), [#52](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/52) and [#64](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/64), and the provenance of the custom Ribbon images ([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90)), were not run or recorded and are accepted as disclosed `v1.2.2` limitations. Publication and matching hashes do not substitute for those checks.

Reviewed implementation baseline: [`d99fefa`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/d99fefaa8fec97348ffb990e066d42371a0cdb69). The `v1.2.2` behavioral claims on this page were then reviewed against that implementation commit; the endpoint comparison to the published tag has no `src/`, `test/` or `demo/` changes. This proves source-review continuity, not fresh package execution. It does not certify a later `main` SHA.

## v1.2.1 — integrity hotfix

`v1.2.1` corrects defects in behavior `v1.2.0` already claimed. It contains no
refactor and no new features, and no supported API name, signature or default
changed.

- provider-lease admission is enforced on **every** runtime entry path, not only
  `DP_Start` ([#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37));
- the settings panel no longer re-enables a keyboard shortcut the user disabled
  ([#42](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/42));
- a write that stops partway returns the `DP_WriteResult` for the work already
  observed, instead of escaping as an exception carrying nothing
  ([#21](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/21));
- an unrecoverable window-style failure no longer presents the form
  ([#47](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/47));
- cleanup no longer destroys the primary error and reports `0` in its place
  ([#48](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/48));
- the Wiki `Workbook_BeforeClose` recipe calls `DP_Stop` rather than the
  low-level helpers ([#17](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/17)).

Certified at [`7d55cc7`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7d55cc76f0b32a393663ab605b3d2c3d5852a71f).
Both hosts — the embedded demo `.xlsm` and the packaged `.xlam`:

```text
standard:       State=PASS; Run=431; Passed=431; Failed=0; CleanupFailures=0
with UI smoke:  State=PASS; Run=434; Passed=434; Failed=0; CleanupFailures=0
```

Certification voided three candidate commits. Every defect it found was in the
regression apparatus, not the component — `git diff ab15c92 7d55cc7 -- src/` is
empty. One of them was that the regression pack had never been runnable inside a
packaged `.xlam`, so these are the first regression figures this project has
gathered from the artifact it actually ships rather than from source alone.

---

## v1.2.0 — safety release

`v1.2.0` is centered on **safe defaults, observable outcomes and runtime containment**.

### Write-back safety

- single-cell default inside Excel Tables;
- explicit `DP_FillTableColumn`;
- `DP_WriteResult`;
- formula preservation with explicit override;
- partial-write reporting (made deterministic in `v1.2.1` — see [#21](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/21)).

### Runtime safety

- one-provider process lease;
- refused-provider teardown/repair guards (completed in `v1.2.1` — see [#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37));
- explicit stale-lease recovery;
- settings namespace isolation;
- explicit application-wide keyboard limitation.

### Native UI safety

- transactional borderless styling;
- rollback;
- `RecoveryRequired` state (consumed from `v1.2.1` — see [#47](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/47)).

### Test-evidence quality

- clean-start preflight;
- `FAIL_DIRTY_START`;
- cleanup-failure accounting;
- mandatory-suite completion tracking;
- observable final-state verification;
- safe recovery from the observed partial-commit `Worksheets.Add` anomaly.

Regression recorded for the `v1.2.0` cycle — source host only:

```text
State=PASS; Run=302; Passed=302; Failed=0; CleanupFailures=0
```

---

## 🔐 Security and trust

This project runs VBA inside Excel and can register application-level UI behavior.

Before deploying in a business-critical workbook:

- review the source used by your build;
- use only expected GitHub Release assets;
- follow your organization's macro policy;
- understand the process-wide provider and keyboard boundaries;
- test the exact Office build/bitness and workbook protection model used in production.

See [SECURITY.md](SECURITY.md).

---

## 🙏 Acknowledgements

Special thanks to [Sam Radakovitz](https://samradapps.com/datepicker) for his Excel Date Picker.

I studied his VBA source code and used it as a reference during the early development of this project, particularly for worksheet integration, calendar layout and Excel table handling.

The project has since evolved substantially, introducing its own architecture, runtime-generated controls, centralized event handling, configurable write-back engine and extensive regression testing.

---

## 📌 Status

**In preparation:** `v1.4.0`, to be certified in [#220](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/220); it is not published until its tag and GitHub Release exist.

**Published release:** [v1.3.0](https://github.com/danielep71/VBA-DATETIMEPICKER/releases/tag/v1.3.0), published on 2026-12-28. Its annotated tag targets [`af3604bda031dd06b10f246b6ec9392cd8fe7994`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/af3604bda031dd06b10f246b6ec9392cd8fe7994). Both packages and the user manual PDF were hashed after testing, published with `release-evidence.json` and `release-manifest.json`, downloaded again and matched. The six manual checks of RELEASING section 8 were not run and were accepted as deviations before tagging, so, as for `v1.2.3`, this is not a full certification under [RELEASING.md](RELEASING.md) ([#219](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/219)).

**Previous release:** [v1.2.3](https://github.com/danielep71/VBA-DATETIMEPICKER/releases/tag/v1.2.3), published on 2026-11-16. Its annotated tag targets [`256382179652b45744d05fda9b02ed380e835504`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/256382179652b45744d05fda9b02ed380e835504). Both packages and the user manual PDF were hashed after testing, published with `release-evidence.json`, downloaded again and matched. The six manual matrices of RELEASING section 8 were not run and were accepted as deviations before tagging, and the user manual PDF was not checked page by page, so, as for `v1.2.2`, this is not a full certification under [RELEASING.md](RELEASING.md) ([#122](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/122)).


The project is suitable for controlled Excel/VBA environments when the documented ownership, settings and application-wide shortcut boundaries are respected.

The codebase remains intentionally conservative about claims it cannot prove:

- ambiguous provider ownership fails closed;
- formula preservation is explicit in the result;
- write scope is not inferred from convenience;
- cleanup quality participates in the test verdict;
- known Excel/platform observability limits are documented rather than hidden.

---

## 👤 Author

**Daniele Penza**

## 📄 License

Licensed under the [Apache License 2.0](LICENSE); see also [NOTICE](NOTICE).

Releases up to and including `v1.2.2` were published under the MIT License,
which continues to apply to those releases.
