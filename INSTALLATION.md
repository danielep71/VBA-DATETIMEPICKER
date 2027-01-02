<div align="center">

# 📦 Installation and Upgrade Guide

### Install, integrate, validate, upgrade, and remove the Excel Date / Time Picker

[![Deployment](https://img.shields.io/badge/Deployment-Source--first-0969da?style=flat-square)](#deployment-model)
[![Validation](https://img.shields.io/badge/Validation-Required-d97706?style=flat-square)](#validation)
[![Security](https://img.shields.io/badge/Security-Review_before_enabling-d73a49?style=flat-square)](SECURITY.md)
[![Version](https://img.shields.io/badge/Version-VERSION_file-6f42c1?style=flat-square)](VERSION)
[![License](https://img.shields.io/badge/License-Apache_2.0-217346?style=flat-square)](LICENSE)

<br>

**Back up · Import one coherent version · Compile · Validate · Preserve caller state**

</div>

---

This guide covers installation, validation, upgrade, recovery, and removal of
**VBA Date / Time Picker**.

> [!IMPORTANT]
> VBA source can execute with the user's Office permissions. Review the exact
> source or use a trusted tagged release, follow the organization's macro
> security policy, and never enable macros in an untrusted workbook.

---

## 🧭 Support baseline

| Item | Requirement |
|---|---|
| Host | Desktop Microsoft Excel for Windows |
| Office bitness | 32-bit and 64-bit Office |
| Version identity | Root `VERSION` file and the selected tag/commit |
| Source policy | Exported repository source is authoritative |
| Licence | Apache 2.0 (releases up to `v1.2.2`: MIT) |
| Current deployment status | Source-first component with embedded-source and optional `.xlam` deployment. |

Compatibility claims apply only to environments actually certified for the
selected release. Read [README.md](README.md), [CHANGELOG.md](CHANGELOG.md), and
the release notes before installation.

<a id="deployment-model"></a>

## 🎯 Deployment model

From `v1.4.0` several copies can run in one Excel process: the add-in beside a workbook with the modules embedded, or two such workbooks. One copy serves each workbook; see [Several copies in one Excel process](README.md#-several-copies-in-one-excel-process). A copy at `v1.3.0` or earlier must run alone. A settings namespace distinguishes persistent configuration; it does not decide which copy runs.

Choose one supported model and keep its source identity explicit:

| Model | Use when | Trust boundary |
|---|---|---|
| Embedded source | The component must travel with a workbook or add-in | Destination project contains the reviewed source |
| Starter workbook | You begin a new workbook that contains the picker (from `v1.4.0`) | Published binary built from the tagged source: hash, tag binding and package checks |
| Tagged source | You build or integrate the component yourself | Tag/commit and exported files define identity |
| Published binary | The project explicitly ships a workbook/add-in asset | Hash, tag binding, and package smoke evidence are required |
| Development source | Focused testing or contribution work | Not a supported release unless the project says otherwise |

Do not combine files from different tags, commits, release assets, local exports,
or copied workbooks.

---

## 📂 Production source package

| Order | Repository source | VBE component | Responsibility |
|---:|---|---|---|
| 1 | `src/modules/M_DatePicker.bas` | `M_DatePicker` | Stable facade: supported enums and types, supported API, and Excel callbacks |
| 2 | `src/modules/M_DP_Core.bas` | `M_DP_Core` | Private implementation (`Option Private Module`): Ribbon callbacks and demo-sheet operations |
| 3 | `src/modules/M_DP_Shared.bas` | `M_DP_Shared` | Private: shared constants (year range, shortcut text, theme colors, form name), the WinAPI availability check and the loaded-form lookup |
| 4 | `src/modules/M_DP_Captions.bas` | `M_DP_Captions` | Private: month and date captions |
| 5 | `src/modules/M_DP_DatePolicy.bas` | `M_DP_DatePolicy` | Private: date selectability and the optional holiday callback |
| 6 | `src/modules/M_DP_MacroNames.bas` | `M_DP_MacroNames` | Private: workbook-qualified callback names |
| 7 | `src/modules/M_DP_Window.bas` | `M_DP_Window` | Private: Windows API declarations and native window operations |
| 8 | `src/modules/M_DP_Timer.bas` | `M_DP_Timer` | Private: live footer clock |
| 9 | `src/modules/M_DP_ContextMenu.bas` | `M_DP_ContextMenu` | Private: right-click menu entry |
| 10 | `src/modules/M_DP_Keyboard.bas` | `M_DP_Keyboard` | Private: Ctrl+Shift+D shortcut |
| 11 | `src/modules/M_DP_GridIcon.bas` | `M_DP_GridIcon` | Private: in-grid icon shape and placement |
| 12 | `src/modules/M_DP_GridIconAsset.bas` | `M_DP_GridIconAsset` | Private: embedded grid-icon image |
| 13 | `src/modules/M_DP_Settings.bas` | `M_DP_Settings` | Private: settings state, defaults, registry persistence and validation |
| 14 | `src/modules/M_DP_SettingsApply.bas` | `M_DP_SettingsApply` | Private: setting setters that store, persist and refresh the integrations |
| 15 | `src/modules/M_DP_WriteBack.bas` | `M_DP_WriteBack` | Private: write-back engine |
| 16 | `src/modules/M_DP_Registry.bas` | `M_DP_Registry` | Private: the list of copies running in the Excel process, and the marker that earlier releases read |
| 17 | `src/modules/M_DP_Lease.bas` | `M_DP_Lease` | Private: runtime lease, entry-point admission and which copy serves a workbook |
| 18 | `src/modules/M_DP_Runtime.bas` | `M_DP_Runtime` | Private: runtime manager, start, stop, repair and the lifecycle cleanup |
| 19 | `src/modules/M_DP_Picker.bas` | `M_DP_Picker` | Private: picker entry points, selection and the Today and Now commands |
| 20 | `src/modules/M_DP_FormBridge.bas` | `M_DP_FormBridge` | Private: initial and selected-date state, refresh and unload |
| 21 | `src/modules/M_DP_ModalPick.bas` | `M_DP_ModalPick` | Private: modal pick that returns the date to the caller |
| 22 | `src/modules/M_DP_DateGrid.bas` | `M_DP_DateGrid` | Private: calendar-grid dates and day-cell state |
| 23 | `src/modules/M_DP_FormKeys.bas` | `M_DP_FormKeys` | Private: form key commands |
| 24 | `src/modules/M_DP_FormLayout.bas` | `M_DP_FormLayout` | Private: calendar-grid geometry |
| 25 | `src/modules/M_DP_SettingsPanel.bas` | `M_DP_SettingsPanel` | Private: settings-panel save and integration refresh |
| 26 | `src/classes/cDatePickerManager.cls` | `cDatePickerManager` | Application-level Excel event orchestration |
| 27 | `src/classes/cDatePickerLabelHook.cls` | `cDatePickerLabelHook` | Runtime MSForms label-event routing |
| 28 | `src/classes/cDatePickerKeyHook.cls` | `cDatePickerKeyHook` | Sends the keys pressed in a settings control or a panel to the form |
| 29 | `src/forms/UF_DatePicker.frm` with adjacent `.frx` | `UF_DatePicker` | Date / Time Picker UI and resources |

Import all twenty-five modules. `M_DatePicker` delegates to the private `M_DP_*`
modules, which call one another without cycles, so none of them compiles
without the others.
An upgrade adds these components; nothing else changes for host code:

| From | Import in addition |
|---|---|
| `v1.3.0` | `M_DP_Registry`, `M_DP_ModalPick` and the class `cDatePickerKeyHook` |
| `v1.2.3` or earlier | All twenty-four `M_DP_*` modules, with the replaced `M_DatePicker`, and the class `cDatePickerKeyHook` |

Additional source. None of it is needed to compile the twenty-nine `src/`
components above:

| Source | Purpose |
|---|---|
| `src/ribbon/customUI.xml`, `_rels/`, `images/` | Optional RibbonX package parts; not VBE modules. Copy into the package's `customUI/` folder, and point the package's root relationship at `customUI/customUI.xml` with the Office 2007 extensibility type (see [RELEASING.md](RELEASING.md#7-build-release-artifacts)) |
| `src/addin/ThisWorkbook.cls` | The published add-in's `ThisWorkbook` code: hides the demo sheet, starts and preloads the picker on open, stops it before close, and clears the picker and grid icons before printing. A build input for the add-in package, copied into the workbook's own `ThisWorkbook` module by `tools/Build-Addin.cmd`. Do not import it: **File → Import** would create a class named `ThisWorkbook1`. For your own workbook, use the lifecycle hooks shown in README instead |
| `src/starter/ThisWorkbook.cls` | The published starter workbook's `ThisWorkbook` code: the lifecycle hooks shown in README, without the demo sheet. A build input, copied in by `tools/Build-Starter.cmd`. Do not import it either |
| `test/M_cDP_Test*.bas` | Regression harness, ten modules imported together: the runner `M_cDP_Test`, the run engine `M_cDP_TestSupport` and eight suite modules. Needs the production source only |
| `demo/M_DP_DEMO.bas` | Demonstration sheet. Optional: needed only for the Ribbon **Demo** command |
| `demo/M_DEMO_BUILDER.bas`, `demo/M_DEMO_FASTMODE.bas`, `demo/M_DEMO_FORMAT.bas`, `demo/M_DEMO_TABLE.bas`, `demo/M_DEMO_BUTTONS.bas` | Demonstration builder, five private modules imported together: sheet template, fast-mode transaction, formatting, tables and buttons. Required by `M_DP_DEMO` |
| `demo/test/M_DEMO_TEST.bas` | Demo regression suites (`DemoFastMode`, `DemoBuilder`). Optional: import it with the harness and the six `demo/` modules to test the demo too |

> [!IMPORTANT]
> The twenty-nine `src/` components above compile on their own. The Ribbon
> **Demo** command reaches the demo package only by name, through
> `Application.Run` on `DP_Demo_IsInstalled` and `DP_Demo_EnsureDemoSheet`
> ([#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86)). Without
> the six `demo/` modules, **Demo** reports that the demo sheet is not part of
> this installation and changes nothing; everything else works.
>
> The compile and test dependencies are:
>
> ~~~text
> M_DP_DEMO.bas     ->  M_DEMO_*.bas
> M_DEMO_*.bas      ->  M_DEMO_FORMAT.bas, M_DEMO_TABLE.bas (shared helpers)
> M_cDP_Test*.bas   ->  production source
> M_DEMO_TEST.bas   ->  M_cDP_TestSupport.bas, M_DEMO_*.bas, production source
> M_DP_Core.bas     ..> M_DP_DEMO.bas (by name, at run time only)
> M_cDP_Test*.bas   ..> M_DEMO_TEST.bas, M_DP_DEMO.bas (by name, at run time only)
> ~~~
>
> The regression harness compiles and runs with the production source alone
> ([#35](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/35)): it
> builds its own result sheet, and its Ribbon demo checks run the demo
> package by name, as production does. The demo-builder suites live in
> `demo/test/M_DEMO_TEST.bas`. The harness asks for that module by name and
> runs its suites when it is imported; without it, the run records an INFO
> row, "Demo suites not run", and dispatches two suites fewer. Import order
> for a full regression project: `src/`, the ten `test/M_cDP_Test*.bas`
> modules, the six `demo/` modules, then `demo/test/M_DEMO_TEST.bas`.

> [!CAUTION]
> A `.frm` and its `.frx` companion are one logical component. Keep them in
> the same directory during import, never import the `.frx` separately, and
> never process it as text.

---

## 🚀 Fresh installation

1. Back up the macro-enabled destination workbook and stop any existing DatePicker runtime.
2. Import the standard module, the three classes, and the UserForm in the listed order. Keep `UF_DatePicker.frx` beside the `.frm`; do not import it separately.
   Import `demo/M_DP_DEMO.bas` and the five `demo/M_DEMO_*.bas` builder
   modules as well only if the workbook should offer the Ribbon **Demo**
   command.
3. Compile the complete VBA project.
   If the package ships the Ribbon, add the `src/ribbon/` parts to the saved
   package as the RibbonX row above describes; VBA compilation does not check
   them.
4. Wire `DP_Start` and `DP_Stop` into the workbook lifecycle if the component must start automatically.
5. Set any deployment-specific settings namespace before the runtime loads.
6. Save, close, reopen, and exercise `DP_Show` and `DP_Close` in a clean Excel session.

### VBE import procedure

1. Open the destination workbook or add-in and press `Alt+F11`.
2. Select the intended project in Project Explorer.
3. Use **File → Import File…** for exported modules, classes, and forms.
4. Confirm component names match the repository source.
5. Run **Debug → Compile VBAProject**.
6. Save in a macro-capable format such as `.xlsm`, `.xlsb`, or `.xlam`
   when the project requires executable VBA.
7. Close and reopen the host before the clean-session smoke test.

Do not paste source into arbitrarily named modules when an exported component is
available. VBE attributes, component identity, form resources, and line endings
are part of a reproducible source installation.

---

## 🧱 Starter workbook

From `v1.4.0` each release publishes `DATETIMEPICKER-starter-vX.Y.Z.xlsm`
([#338](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/338)), a clean workbook that already
contains the twenty-nine `src/` components and the `ThisWorkbook` code. Use it
to begin a new workbook; to add the picker to an existing one, import the source
as above.

1. Download it from the
   [Releases page](https://github.com/danielep71/VBA-DATETIMEPICKER/releases) and
   verify its SHA-256 as for the add-in ([Download and verify](#download-and-verify)).
2. Right-click the file, open **Properties**, and unblock it if Windows marked it
   as having come from another computer.
3. Open it and allow its macros if your policy permits. Select the yellow cell of
   the **Start here** sheet: the calendar icon appears beside it.
4. Save it under your own name, add your sheets and code, and delete the sheet
   when you no longer need it.

The starter holds no demo, no regression harness and no Ribbon group. To upgrade
a workbook made from it, follow [Upgrade](#upgrade); to take the picker out,
follow [Removal](#removal).

---

## 📥 Published add-in installation

Use this path when the project ships a `.xlam` asset and your Excel policy
permits add-in installation. It is the **published binary** model from the
deployment table: identity comes from the asset hash and its tag binding, not
from source you imported.

### Download and verify

1. Open the
   [Releases page](https://github.com/danielep71/VBA-DATETIMEPICKER/releases)
   and choose the release you intend to run.
2. Download the `.xlam` asset. Take the exact filename from the Release page.
3. Verify its SHA-256 against the value published on that release before
   enabling macros. Releases from `v1.2.0` onward publish one; for earlier
   releases, compare against the digest GitHub shows for the asset:

   ~~~text
   certutil -hashfile "<asset filename>" SHA256
   ~~~

4. Stop if the hash does not match. A mismatch means the file is not the
   published artifact, whatever its name.

Each release from `v1.2.3` also publishes the user manual as
`DATETIMEPICKER-user-manual-vX.Y.Z.pdf`, with its SHA-256. The same manual is
[`docs/USER_MANUAL.md`](docs/USER_MANUAL.md) in the repository.

### Install and enable

1. Right-click the downloaded file, open **Properties**, and unblock it if
   Windows marked it as having come from another computer (**General** tab,
   **Unblock** checkbox).
2. Copy it to your add-ins location, or to any trusted location your policy
   allows.
3. In Excel choose **File → Options → Add-ins**, set **Manage** to
   **Excel Add-ins**, and select **Go…**.
4. Use **Browse…** to select the file, then tick it in the list and confirm.
5. Close and reopen Excel so the add-in loads in a clean session.

> [!NOTE]
> Loaded from an **At startup, open all files in** folder, `v1.2.2` starts its
> runtime, but its right-click entry can be missing
> ([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113)). Turn the
> right-click setting off and on again to restore it. From `v1.2.3` the add-in
> restores a missing entry itself when you right-click a cell.

### Validate

1. Confirm the picker's Ribbon group appears on the **Home** tab. In `v1.2.2`,
   it is labelled **DateTime Picker**; from `v1.2.3` it is labelled
   **Date / Time Picker**.
2. Select a date-formatted cell and confirm the entry path you expect —
   grid icon, context menu, keyboard shortcut or Ribbon — opens the picker.
3. Write a date back and confirm the target cell receives it.
4. Confirm no message appears saying that this copy cannot run together with
   another one. It means that a copy at `v1.3.0` or earlier is active in the
   same Excel process.

Do not assume anything about what a published `.xlam` contains. Package contents
are release-specific and are determined by that release's build and
certification process — the `v1.2.1` package, for instance, ran the regression
pack inside the packaged add-in as part of its certification. Consumer
validation should use the supported user-facing paths above; certification
evidence for the exact package is recorded in the release itself.

### Remove

1. **File → Options → Add-ins → Manage: Excel Add-ins → Go…** and clear the
   checkbox.
2. Close Excel, then delete the `.xlam` file.
3. Reopen Excel and confirm the Ribbon group and all entry paths are gone.

Clearing the checkbox alone leaves the file registered for re-enabling. Deleting
the file without clearing the checkbox leaves Excel reporting a missing add-in on
every start.

---

<a id="validation"></a>

## ✅ Validation

A successful import is not sufficient evidence that the installation is correct.

- Run `TST_DP_RunAll` when the regression harness is installed. Save the workbook with its macros first, because one suite opens copies of it.
- For UI changes or package certification, run `TST_DP_RunAll_WithUISmoke`, then show and close the form manually.
- Verify ordinary single-cell write-back, explicit table-column fill, formula preservation, protected/array-formula behavior, and structured results.
- With a second copy from `v1.4.0` or later open, verify that each workbook shows one icon and one right-click entry, and that closing one copy leaves the other working.
- Exercise the enabled keyboard, context-menu, grid-icon, double-click, and Ribbon entry paths.

### Minimum installation evidence

~~~text
Source tag or full commit SHA:
VERSION:
Files imported:
Excel version/build:
Office bitness:
Operating system:
Compile:
Consumer smoke:
Regression/certification:
Cleanup:
Skipped or unverified:
~~~

Treat a skipped, incomplete, cleanup-failed, or wrong-environment run as not
certified. Static checks and source review do not replace execution in Excel.

---

<a id="upgrade"></a>

## ⬆️ Upgrade

Before upgrading:

1. read the complete version-to-version changelog;
2. back up the host and export any local modifications;
3. stop or clean up active component state;
4. identify every required production component;
5. decide whether stored configuration or generated assets are compatible.

- Stop the old provider before replacing source or an add-in.
- Import the components that are new in the release; the table under the import list names them.
- Replace the complete module/class/form package from one version; keep the `.frm` and `.frx` synchronized.
- Review write-back, settings, access-path, provider-lease, and formula-preservation changes in the changelog.
- Do not run a copy at `v1.3.0` or earlier together with a newer one.

After replacement, compile and repeat the full installation validation. Do not
claim an upgrade is non-breaking solely because VBA signatures compile.

### Local modifications

A locally modified copy is a fork. Diff it against the old and new exported
source, reapply changes deliberately, and retest. Do not overwrite it and assume
the local behavior survived.

---

## 🧯 Troubleshooting

| Symptom | Check |
|---|---|
| Compile error or missing procedure | Confirm every required component was imported from one version and optional dependencies are present. |
| Ambiguous name | Remove duplicate/legacy modules; do not paste new source beside old components. |
| Form missing controls or corrupt UI | Re-import the `.frm` with its exact adjacent `.frx`. |
| Behavior differs by workbook | Check caller, active-object, settings namespace, references, locale, and date-system assumptions. |
| 32/64-bit failure | Confirm the tested Office bitness and conditional WinAPI declarations. |
| Excel left altered after failure | Run the documented recovery/cleanup path; do not blindly force global state. |
| Security warning | Verify source origin, signature/hash where provided, trusted location policy, and macro settings. |
| Output differs from reference | Confirm exact version, inputs, parameterization, tolerance, environment, and reference independence. |

If recovery is uncertain, save user data separately, close Excel, reopen a clean
session, and reproduce with a minimal sanitized workbook before changing code.

Report suspected vulnerabilities privately under [SECURITY.md](SECURITY.md).

---

<a id="removal"></a>

## 🗑️ Removal

1. Call `DP_Stop` in the copy you remove and close the form.
2. Remove DatePicker callbacks, Ribbon/custom UI, shortcuts, context-menu entries, timers, grid icons, and lifecycle hooks as applicable.
3. Remove the production components, compile, save, and reopen Excel to confirm no runtime registration remains.

Removing files does not automatically remove workbook formulas, Ribbon XML,
registry settings, trusted-location configuration, cached add-ins, shortcuts,
scheduled callbacks, or other integrations. Remove only state the component
owns and document anything intentionally retained.

---

## 🔐 Security and privacy

- Obtain source and assets from the official repository or a verified release.
- Compare the selected tag, `VERSION`, release notes, and any published hash.
- Review VBA before enabling macros.
- Do not test with client, personal, regulated, or confidential workbooks.
- Inspect example and release workbooks for links, connections, names,
  properties, hidden content, and embedded code.
- Follow organizational macro, add-in, trusted-location, and signing policy.
- Report vulnerabilities through [SECURITY.md](SECURITY.md), not publicly.

---

## 📚 Related documentation

- [docs/USER_MANUAL.md](docs/USER_MANUAL.md) — how to use the picker in Excel, for end users
- [README.md](README.md) — capabilities, requirements, and public API
- [CHANGELOG.md](CHANGELOG.md) — version history and compatibility
- [CONTRIBUTING.md](CONTRIBUTING.md) — source and validation standards
- [RELEASING.md](RELEASING.md) — maintainer release and provenance procedure
- [SECURITY.md](SECURITY.md) — private vulnerability reporting
- [LICENSE](LICENSE) — Apache 2.0 licence terms

---

### Installation principle

> Install one identifiable source version, compile it, exercise its real host
> behavior, and keep evidence of what was—and was not—validated.
