# Feature request: design details

Optional design checklists for the **Feature request** issue form. Copy the
sections that apply to your proposal into its **Design details** field and fill
them in. Leave out sections that do not apply.

## 🎯 Write-back / target scope

<details>
<summary>Expand when the feature writes worksheet data, changes target resolution, or adds Table behavior</summary>

<br>

Describe the intended target:

- [ ] Active cell
- [ ] Current selection
- [ ] Multi-area selection
- [ ] Resolved Table data cell
- [ ] Entire Table data column
- [ ] Specified `Range`
- [ ] Other

```text
How target is selected:
Can target expand beyond visible selection:
What constitutes explicit user/caller intent:
Preview/confirmation required:
Behavior if target changes before write:
```

Current safety baseline:

```text
normal calendar / Today / Now
    → selected/resolved cell scope

DP_FillTableColumn
    → explicit whole Table data-column scope
```

Explain why the proposed behavior should preserve or change that distinction.

### Partial write

Should the operation:

- [ ] Be all-or-nothing
- [ ] Permit partial success and report it
- [ ] Skip protected/locked cells
- [ ] Skip formulas
- [ ] Fail on any non-writable cell
- [ ] Other

If partial success is allowed, describe the result contract.

</details>

---

## 🧮 Formula behavior

<details>
<summary>Expand when formula cells can be targeted, displayed dates are used, or overwrite policy changes</summary>

<br>

Current default:

```text
literal value        → writable
ordinary formula     → preserved
date-returning formula → preserved
array formula        → non-overridable failure
```

Proposed behavior:

```text
Ordinary formula:
Date-returning formula:
Array formula:
Explicit overwrite:
Persisted preference:
```

Questions to address:

- should a formula remain eligible to initialize the picker?
- should it remain protected from write-back?
- should destructive overwrite require a per-call opt-in?
- should the feature add a new `DP_WriteResult` classification?
- how should formula skips appear in diagnostics?

> [!CAUTION]
> A cell displaying a date is not necessarily a literal date cell.

</details>

---

## 🧾 Result / diagnostic contract

<details>
<summary>Expand when the feature can partially succeed, refuse safely, or needs new diagnostics</summary>

<br>

Should it:

- [ ] Remain fire-and-forget
- [ ] Return a Boolean
- [ ] Return / extend `DP_WriteResult`
- [ ] Return / extend `DP_WindowStyleResult`
- [ ] Introduce a new structured result type
- [ ] Log to the Immediate Window
- [ ] Produce a user-facing message
- [ ] Introduce machine-readable status/failure categories
- [ ] Preserve the current contract with no new diagnostics

Describe the desired contract:

```text
Attempted work:
Successful work:
Skipped work:
Failed work:
Refusal:
Recovery required:
Address/object identity included:
```

### If proposing a new result type

Explain why an existing result type does not fit the domain.

A worksheet write result and a native-window transaction are deliberately
different result domains today.

</details>

---

## ⚙️ Settings / persistence / namespace

<details>
<summary>Expand when the feature introduces a setting, changes persistence, or depends on deployment identity</summary>

<br>

Should the feature be:

- [ ] Session-only
- [ ] Persisted
- [ ] Per Windows user
- [ ] Per DatePicker namespace
- [ ] Per workbook
- [ ] Per add-in deployment
- [ ] Other

```text
Proposed setting:
Default:
Persistence lifetime:
Migration behavior:
```

Current persistence baseline:

```text
legacy/default base: VBA_DATETIMEPICKER
optional namespace:  VBA_DATETIMEPICKER__<stable namespace>
```

Current namespace rules:

- namespace is configured before first settings load;
- namespace locks after load;
- no automatic migration from legacy scope;
- namespace should represent stable deployment identity;
- namespace is not runtime-provider identity.

If proposing workbook-specific persistence, explain whether it should be:

```text
explicit namespace chosen by host
```

or:

```text
automatic workbook-derived identity
```

and how rename / Save As / file move should behave.

### Sensitive data

The DatePicker settings store must not become a credential or secret store.

If the feature requires secrets, explain why this repository is the right place
for them at all.

</details>

---

## 🪪 Runtime provider ownership / multi-provider behavior

<details>
<summary>Expand when the feature affects startup, teardown, shared Excel resources, provider coexistence, or the lease</summary>

<br>

Current model:

```text
from v1.4.0: several copies per Excel process, one serves each workbook
through v1.3.0: one copy per Excel process
```

List of running copies, an environment variable of the Excel process:

```text
VBA_DATETIMEPICKER_RUNTIME_REGISTRY
```

What should change?

- [ ] No ownership change
- [ ] Better diagnostics about the running copies
- [ ] Stale-owner recovery improvement
- [ ] Another copy should serve a workbook
- [ ] Ownership should move between providers
- [ ] Resource ownership should become per workbook
- [ ] Other

Describe:

```text
Provider identity:
Resource identity:
Acquisition:
Conflict behavior:
Teardown ownership:
Dead/stale owner detection:
Recovery:
```

### Application-wide resources affected

- [ ] `Application.OnKey`
- [ ] Application events
- [ ] `Application.OnTime`
- [ ] CommandBars/context menu
- [ ] Worksheet Shape naming
- [ ] Other

> [!IMPORTANT]
> A settings namespace does not solve runtime ownership.
>
> Persistence identity and process-level ownership have different lifetimes.

### Mixed-version behavior

How should the feature behave with:

```text
new version + current release
new version + v1.2.0 (lease checked only in DP_Start)
new version + pre-v1.2.0
```

A released old provider cannot be retrofitted with a protocol it never had.

</details>

---

## 🧠 Application state / event ownership

<details>
<summary>Expand when Application.EnableEvents, manager creation, selection events, or shared Excel state changes</summary>

<br>

Current baseline:

```text
normal DatePicker entry points
    → preserve caller Application.EnableEvents

DP_RepairRuntime
    → explicit recovery path that may re-enable events
```

Proposed behavior:

```text
Caller state read:
Caller state changed:
State restored:
Failure path:
Repair behavior:
```

Questions:

- does the feature require events to be enabled?
- can it operate while the caller deliberately has events disabled?
- should inability to operate be a refusal or an automatic repair?
- which component owns the repair decision?
- can the feature create event recursion/re-entrancy?

Avoid hidden repair behavior in ordinary entry points unless the use case truly
requires a contract change.

</details>

---

## ⌨️ Keyboard / right-click / grid-icon / Ribbon access

<details>
<summary>Expand when the feature adds or changes a way to open or invoke the DatePicker</summary>

<br>

Affected access paths:

- [ ] Right-click
- [ ] In-grid icon
- [ ] Double-click
- [ ] `Ctrl + Shift + D`
- [ ] RibbonX
- [ ] Caller-provided button/macro
- [ ] New access path

Current valid configuration:

```text
ShowRightClick = False
ShowGridIcon = False
OpenOnDoubleClick = False
EnableKeyboardShortcut = False
```

Zero built-in interactive access paths are permitted.

Describe the new access path:

```text
Registration lifetime:
Owner:
Persistence:
Conflict behavior:
Teardown:
Callback identity:
```

### If keyboard-based

Excel's `Application.OnKey` exposes no getter for the predecessor binding.

Explain:

- key combination;
- collision behavior;
- removal behavior;
- why the chosen key is appropriate;
- whether Excel default or a third-party binding is expected after teardown.

Do not design around restoring an unknown predecessor unless new platform
capability makes it observable.

</details>

---

## 📌 In-grid icon / worksheet Shape

<details>
<summary>Expand when the feature changes grid-icon rendering, placement, interaction, or ownership</summary>

<br>

Describe:

```text
When icon appears:
When icon hides:
When icon is created:
When icon is deleted:
Shape name/identity:
Protected-sheet behavior:
```

Consider:

- worksheet deletion;
- Shape deletion;
- stale retained object references;
- protected drawing objects;
- `UserInterfaceOnly`;
- high-frequency selection performance;
- accidental deletion of unrelated Shapes;
- multiple workbook/provider interaction.

Prefer reuse/move/hide over recreate-on-every-selection unless measurement shows
a reason to change.

</details>

---

## ⏱️ Timer / live clock

<details>
<summary>Expand when the feature uses Application.OnTime, periodic work, or background-like scheduling</summary>

<br>

```text
Interval:
Scheduled procedure:
Qualification:
Stored scheduled time:
Cancellation:
Excel shutdown behavior:
VBA reset behavior:
```

Questions:

- who owns the scheduled callback?
- how is exact cancellation identity retained?
- what prevents duplicate scheduling?
- what happens if the callback fires after the form closes?
- can a failure create an uncontrolled rescheduling loop?

The DatePicker has no background service; periodic behavior is still executed by
Excel/VBA in the user session.

</details>

---

## 🖼️ UserForm / interaction design

<details>
<summary>Expand when the feature changes visual layout, controls, keyboard behavior, overlays, or accessibility</summary>

<br>

Describe the proposed interaction:

```text
Normal mode:
Compact mode:
Keyboard:
Mouse:
Focus:
Overlay behavior:
```

Consider:

- modeless workflow;
- keyboard navigation;
- focus retention;
- screen scaling / DPI;
- high contrast;
- localization;
- runtime-created controls;
- `.frm` / `.frx` impact;
- visual recovery after errors.

Attach a mockup if it materially clarifies the request.

</details>

---

## 🪟 WinAPI / native-window behavior

<details>
<summary>Expand when the feature changes positioning, borderless styling, drag behavior, native APIs, or monitor handling</summary>

<br>

Proposed native behavior:

```text
API(s):
Window identity:
32-bit path:
64-bit path:
Commit point:
Rollback:
Recovery if rollback fails:
```

Current styling result domain:

```vb
DP_WindowStyleResult
```

with:

```text
Attempted
Applied
Committed
RolledBack
RecoveryRequired
FailedStep
LastApiError
```

If the proposal adds another native mutation, explain:

- whether it belongs in the same transaction;
- how partial commit is detected;
- how rollback works;
- how the post-operation state is independently verified;
- what happens when the window handle cannot be resolved;
- multi-monitor behavior.

</details>

---

## 🧪 Regression harness / testability

<details>
<summary>Expand when the feature needs new tests, changes harness behavior, or is difficult to reproduce naturally</summary>

<br>

How should the feature be tested?

- [ ] Standard regression case
- [ ] UserForm UI smoke
- [ ] Failure-path test
- [ ] Dirty-start test
- [ ] Cleanup test
- [ ] Multi-workbook test
- [ ] Multi-provider test
- [ ] Settings persistence test
- [ ] Formula/write-back test
- [ ] Protected-sheet test
- [ ] Native-state test
- [ ] 32-bit Office
- [ ] 64-bit Office
- [ ] Multi-monitor
- [ ] Package-level `.xlam` test
- [ ] Demo update
- [ ] Manual characterization only

```text
Proposed test cases:
```

Current harness states:

```text
PASS
FAIL
FAIL_CLEANUP
FAIL_DIRTY_START
INCOMPLETE_SKIPPED
```

A feature should not weaken the meaning of `PASS`.

### Hard-to-reach failures

If the feature needs a test-only seam:

```text
Why natural input cannot reproduce the failure:
How the seam is armed:
How it is consumed/reset:
How production behavior is protected:
How side effects are verified independently:
```

</details>

---

## 📦 Deployment / packaging

<details>
<summary>Expand when the feature behaves differently in embedded source, .xlam, demo workbook, or Ribbon package</summary>

<br>

Should the feature support:

- [ ] Embedded source
- [ ] `.xlam`
- [ ] Demo `.xlsm`
- [ ] Ribbon-enabled package
- [ ] All supported deployment modes

```text
Deployment-specific behavior:
Additional package content:
Upgrade impact:
Removal/uninstall impact:
```

Consider whether the feature requires:

- new Ribbon XML;
- new binary form resources;
- new release asset;
- workbook event wiring;
- host-specific configuration.

Source and package behavior should not silently diverge.

</details>

---

## 🚦 Release / provenance / automation

<details>
<summary>Expand when the feature concerns CI, release evidence, manifests, checksums, workflow health, or artifact provenance</summary>

<br>

What is the requested guarantee?

- [ ] Static repository checks
- [ ] Workflow health / failed-run visibility
- [ ] VBA source certification
- [ ] Package-level `.xlam` / `.xlsm` smoke
- [ ] Exact source ↔ release asset binding
- [ ] Checksums
- [ ] Machine-readable manifest
- [ ] Release gate
- [ ] Other

```text
Requested evidence:
Failure condition:
Release should be blocked when:
```

Keep these concepts distinct:

```text
source regression
package validation
workflow success
artifact provenance
```

A passing source regression alone does not cryptographically prove a later-saved
binary was built from that exact source.

### Repository credentials

If workflow changes are proposed, explain:

```text
Secrets required:
Environment:
Permissions:
Third-party actions:
Contributor-controlled code executed:
```

The repository-level `analytics` environment is not a workflow-identity
boundary. No job that executes repository build/test/release code should
declare it or receive the `TRAFFIC_APP_PRIVATE_KEY` secret or the short-lived
App token (passed as `TRAFFIC_TOKEN` only to the traffic API fetch step).

</details>

---

## 🔐 Security / privacy impact

<details>
<summary>Expand when the feature touches trust boundaries, external data, logging, credentials, or destructive behavior</summary>

<br>

Does the proposal:

- [ ] Write workbook data
- [ ] Read workbook values
- [ ] Persist data in the registry
- [ ] Log worksheet addresses / metadata
- [ ] Execute callbacks by name
- [ ] Use WinAPI
- [ ] Add a GitHub secret
- [ ] Add an external dependency
- [ ] Access the network
- [ ] Add a release binary/resource
- [ ] None of the above

```text
Security/privacy impact:
Sensitive data involved:
Mitigation:
```

Do not propose storing credentials in DatePicker settings.

If the feature fundamentally requires secret management, explain why that belongs
inside this project rather than the host application.

</details>
