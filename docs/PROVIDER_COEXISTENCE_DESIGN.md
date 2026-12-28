# Provider coexistence design

**Status:** proposed design for
[#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14), target
`v1.4.0`. No runtime behaviour changes with this document.

**Decided by the maintainer on 2026-12-28:** the active host owns the keyboard
shortcut.

This document fixes the ownership and arbitration model before any code is
written, as #14 requires. Each decision names the source it replaces and the
facts that must still be proven in Excel. Nothing here is a claim that
coexistence already works.

## 1. Terms

| Term | Meaning |
| --- | --- |
| Provider | One loaded copy of the DatePicker VBA project: the add-in, or a workbook with the modules embedded. |
| Host | The workbook that contains the provider's VBA project (`ThisWorkbook` from inside it). |
| Registry | The application-wide record of the providers admitted in this Excel process. It replaces the single-owner lease. |
| Entry | One provider's record in the registry. |
| Token | The provider's runtime owner identity. It lives only in the Excel process. |
| Serving provider | The one provider that drives the shared interactive surfaces for a given workbook. |
| Legacy provider | A copy at `v1.3.0` or earlier, which knows only the single-owner lease. |

## 2. Where the code stands

| Surface | Today | Why it blocks coexistence |
| --- | --- | --- |
| Admission | `M_DP_Lease` keeps one owner token on a temporary command bar. A second copy is refused (#37). | The model is exclusive by design. |
| Events | `cDatePickerManager` handles `Application` events for every workbook and never looks at its host. | Two managers would both react to the same cell. |
| Shortcut | `M_DP_Keyboard` binds `^+d` with `Application.OnKey` and clears it by key alone. | Clearing the key removes whoever holds it. |
| Context menu | `M_DP_ContextMenu` finds its entry by the shared tag `VBA_DATETIMEPICKER`. | Removal deletes every tagged entry, including another provider's. |
| Grid icons | `M_DP_GridIcon` stamps an owner token in the marker (`dp-owner-v1=`), but ownership is decided at product level (#53). | Cleanup purges every DatePicker icon in every open workbook. |
| Timers | `M_DP_Timer` registers `Application.OnTime` with a workbook-qualified callback (#27, #56). | Already provider-specific; only untested with two providers. |
| Native window | `M_Window_GetUserFormHwnd` calls `FindWindow` with the form caption. | Two picker forms have the same caption. |
| Repair | `DP_RepairRuntime` cleans and rebuilds every registration; `DP_ForceReleaseProviderLease` deletes the lease whoever owns it. | Both are process-wide. |

## 3. Decisions

### D1. A provider registry replaces the single-owner lease

The registry stays on the same temporary command bar,
`__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__`. Each admitted provider adds
one hidden temporary control, its entry, under a new tag. The entry payload is
one versioned string in `Parameter`:

```text
v2|<token>|<kind>|<host name>
```

- `<token>` uses the existing generator (`M_Lease_NewOwnerId`).
- `<kind>` is `addin` when the host is an add-in, otherwise `workbook`.
- `<host name>` is `ThisWorkbook.Name`. It comes last and is read to the end
  of the string, so a name is taken whole whatever characters it contains.

Entries keep their creation order; the order is the registration order used in
D4. Two more hidden controls carry shared state: the shortcut holder (D5) and
a generation counter that every registry write increments (D6).

VBA runs one procedure at a time in the Excel process, so a read followed by a
write of the bar is not interleaved with another provider's write. Every write
is still verified by re-reading, as the lease does today.

**Fail closed, as in #37.** A bar whose content cannot be read, a control with
an unknown tag, a malformed payload, a repeated token or a repeated host name
make the registry *unverifiable*. An unverifiable registry admits no one and
is never modified or deleted by this component.

### D2. Runtime identity is the token; the host name is the liveness key

Two open workbooks cannot have the same name in one Excel process. The host
name therefore identifies at most one loaded project at any moment, and it can
be checked without running code in another project.

- A live provider keeps its entry's host name current. It compares the entry
  with `ThisWorkbook.Name` at every admission check and after a save, and
  rewrites the entry when the name changed (Save As, first save).
- The token never contains the host name, so ownership does not change on a
  rename (the reason given in `M_Lease_NewOwnerId` still holds).
- The settings namespace (#26) is not used anywhere in the registry.

### D3. Liveness: live, dormant, dead

A provider classifies every *other* entry without calling into it:

| State | Evidence | What a survivor may do |
| --- | --- | --- |
| Live or dormant | A workbook with the entry's host name is open. | Nothing. The entry and everything stamped with its token are untouchable. |
| Dead | No open workbook has that host name. | Remove the entry and reclaim its registrations (D10). |

A survivor cannot tell a live provider from a dormant one (host open, VBA
state lost after a reset), and does not need to: both are left alone. This is
the difference #14 asks for between stale ownership and a temporarily inactive
but live provider.

A provider never runs `Application.Run` against another provider to probe it.
A qualified call can open a closed file, and it would execute code in a project
whose state is unknown.

**Self re-adoption after a VBA reset.** A reset clears the token while the
registry keeps the entry. When a provider with no token finds an entry whose
host name equals its own `ThisWorkbook.Name`, that entry can only be its own
earlier registration, or one left by a dead host of the same name; no other
loaded project can have that name. The provider adopts the entry and its token.
Its icons and its context-menu entry are then its own again, with no orphan
left behind. This replaces today's policy of refusing until Excel is restarted.

**Vanished registry.** The path added for #113 stays: a provider that holds a
token and finds no bar re-registers silently.

### D4. One serving provider per workbook

Every provider computes the same answer from the registry alone, so no
messages are needed:

1. If the workbook hosts an admitted provider, that provider serves it.
2. Otherwise the first registered `addin` entry serves it.
3. Otherwise the first registered entry serves it.

When no workbook is active, rules 2 and 3 pick the provider.

Dead entries are removed before the rule is applied. With one provider the
rule returns that provider for every workbook, which is today's behaviour.

The rule governs the **shared interactive surfaces** only: the shortcut, the
context-menu entry, the grid icon and the event-driven picker behaviour.
An **explicit call** always works on the provider that was called, whatever it
serves: a Ribbon button, a macro run from Alt+F8, `DP_Show` and the rest of the
supported API. This is how a provider without the shortcut stays usable.

### D5. Shortcut: the active host owns it

`Application.OnKey` has one binding per key and no getter.

- The provider serving the active workbook binds `^+d` to its own qualified
  callback and records its token in the shortcut-holder control.
- A hand-off is an overwrite: the new serving provider binds the key. The
  previous holder does nothing on deactivation, so there is no window in which
  one provider clears a key the other has just bound.
- A provider clears the key (stop, host close, shortcut disabled by setting)
  only when the holder control carries its own token, and then clears the
  holder. Another serving provider binds again at its next reconciliation (D6).
- A holder token that belongs to a dead entry is reclaimed with the entry.
- A provider whose `EnableKeyboardShortcut` setting is off never binds. When
  it becomes the serving provider of the active workbook and the holder control
  names another provider, it clears the key and the holder: the setting of the
  serving provider wins. This and the overwrite above are the only cases in
  which a provider changes a registration it did not make, and they are the
  arbitration itself: the key is one slot shared by the whole process.

An `Application.OnKey` assignment made by other code is never restored. The
component cannot read it, so clearing means returning the key to Excel's
default. This limit is documented, not worked around.

### D6. Reconciliation

Each provider has its own manager and receives every `Application` event.
At the events below it reads the registry generation; when the generation or
the active workbook changed since its last look, it recomputes D4 and brings
its own registrations in line:

- workbook and window activation, workbook open and new workbook;
- its own start, stop and repair, and every explicit entry point;
- selection change and right-click, where only the generation is read.

If it serves the active workbook it ensures its shortcut, its context-menu
entry and its grid icon. If it does not, it removes its own context-menu entry,
hides or purges its own icons in that workbook and ignores selection events
there. It never touches another provider's registrations in either case.

The generation read on the selection path must be measured before it is
accepted (see section 5); #243 showed that this path is sensitive.

### D7. Context menu

The legacy tag `VBA_DATETIMEPICKER` stays. Each entry also carries its
provider's token in `Parameter`.

- A provider adds, finds and removes only the entry with its own token.
- At right-click the serving provider ensures its entry and the others remove
  theirs, so one entry is shown.
- An entry whose token belongs to a dead entry, to no entry, or that has no
  token, is reclaimable. An entry without a token can only be a leftover:
  a running legacy provider holds the legacy lease, and then no `v1.4.0`
  provider is admitted at all (D12).
- After a VBA reset a dormant provider cannot remove its entry, so two entries
  can be visible until it is entered again. That state is accepted and
  documented; both entries work.

### D8. Grid icons

The carrier does not change (`dp-owner-v1=<token>` in the alternative text).

- Icons are stamped with the registry token only. No icon is created before
  admission, so the separate session token of `M_GridIcon_SessionOwnerToken`
  goes away.
- *Mine* means the marker token equals this provider's token. Show, move, hide
  and delete act on *mine* only.
- *Reclaimable* means a product-owned icon (#53 predicate, unchanged) whose
  token is not in the registry, or a legacy v0 icon. The provider serving that
  workbook deletes it.
- An icon with another registered token is untouchable.
- A shape named `DP_GridIcon` with no valid marker stays foreign and untouched.
- When the serving provider of a workbook changes, the previous one purges its
  own icons from that workbook at its next reconciliation.

### D9. Timers

The mechanism does not change: every registration already names this
provider's qualified callback, and the bookkeeping is module state of one
project. The work is a regression that runs two clocks and stops one.

A survivor never cancels another provider's `OnTime` registration: it cannot
know the exact time and procedure. A registration left by a host that closed
without teardown is outside what a survivor can repair, and is recorded as a
known limit.

### D10. Stale ownership and repair

| Resource of a dead entry | Reclaimed by | How |
| --- | --- | --- |
| Registry entry | Any provider, at its next reconciliation | Remove the control. |
| Shortcut holder | The provider serving the active workbook | Bind its own callback, or clear the key if its shortcut is off. |
| Context-menu entry | The provider serving the workbook that is right-clicked, and any repair | Delete the entry with the dead token. |
| Grid icons | The provider serving the workbook that contains them | Delete. |
| `OnTime` registration | No one | Known limit (D9). |
| Picker form and window | No one | They die with their project. |

`DP_RepairRuntime` is scoped to the calling provider: it cleans and rebuilds
that provider's registrations, keeps its entry, and reclaims what the table
allows. It never touches a live or dormant provider.

`DP_ForceReleaseProviderLease` keeps its name and stays the operator's last
resort. It deletes the whole registry, as it deletes the whole lease today.
Live providers come back through the vanished-registry path at their next
event; dormant and dead ones do not. The registration order can change, and
with it the provider chosen by rules 2 and 3 of D4.

### D11. Native window identity

`M_Window_GetUserFormHwnd` stays the only resolver. It must return the window
of the form instance it was given, never the first window with that caption.

- Proposed: ask the form object itself for its window
  (`IUnknown_GetWindow` in `shlwapi`), which needs no caption and no search.
- Fallback: enumerate the top-level windows of the `ThunderDFrame` and
  `ThunderXFrame` classes that belong to this process and carry the caption.
  Exactly one match is accepted. More than one returns 0, and every caller
  already treats 0 as "no native operation".
- The caption is never changed (#3).

### D12. Mixed versions

Legacy providers stay exclusive; coexistence is between `v1.4.0` and later.

| First in the process | Second | Result |
| --- | --- | --- |
| Legacy (holds the legacy marker) | `v1.4.0` | `v1.4.0` sees a legacy owner and is refused, as today. |
| `v1.4.0` (registry without a legacy marker) | Legacy | The legacy copy reads the bar as unverifiable and refuses itself. |

The last `v1.4.0` provider to stop deletes the bar, so a legacy copy can start
afterwards.

## 4. What stays as it is

- #53 product-level ownership of grid icons, and its fail-closed handling of
  unrelated shapes.
- #37 fail-closed admission: an unverifiable registry is never treated as free.
- #50 transactional cleanup, now bounded to the calling provider.
- #26 settings namespaces. Two providers with the same namespace share their
  saved settings; that is persistence, not runtime ownership.

## 5. Facts to prove in Excel before the code depends on them

| # | Question | Decision that depends on it |
| --- | --- | --- |
| P1 | Does `IUnknown_GetWindow` return the UserForm window on 32-bit and 64-bit Office? | D11 |
| P2 | Does `Application.Workbooks(name)` resolve an installed add-in and a hidden workbook, and is the name unique across both? | D2, D3 |
| P3 | Does every provider's manager receive `Application` events while another workbook is active? | D6 |
| P4 | Does an `OnKey` binding made inside a `WorkbookActivate` handler take effect, and does a second project's binding replace it cleanly? | D5 |
| P5 | After a VBA reset, do the bar, its controls and the context-menu entry survive, with the module state empty? | D3 |
| P6 | When the workbook that created the bar closes, do the bar and the other providers' controls survive? | D1, #113 |
| P7 | What does one generation read cost on the selection path, measured against the #243 baseline? | D6 |

A "no" changes the decision it is listed against, and the design is updated
before the dependent code is written.

## 6. Delivery plan

Each step is one pull request into `release/v1.4.0` and is safe to release on
its own. Admission stays exclusive until step 5, so the refusal model is not
weakened before every surface is owner-aware.

| Step | Content | Coexistence visible |
| --- | --- | --- |
| 1 | This design. Probes P1 to P7 run on the maintainer's Excel and recorded in #14. | No |
| 2 | Instance-exact window resolution (D11). | No |
| 3 | Owner token on the context-menu entry; bounded removal (D7). | No |
| 4 | Token-equality grid ownership and the reclaim rule (D8). | No |
| 5 | Registry, liveness, self re-adoption and mixed-version rule (D1 to D3, D12); serving rule, reconciliation and shortcut holder (D4 to D6); repair scope (D10). Admission opens to several providers. | Yes |
| 6 | Two-provider regression (add-in with embedded copy, two embedded workbooks, stop, close and reset of either one), timer isolation (D9), documentation and Wiki notes. | Yes |

Step 6 needs a second and a third test host in one Excel instance. The build
tooling produces one add-in and one demo workbook today, so the step includes
that tooling; its cost in release time is tracked with #349.

## 7. Acceptance criteria of #14, by decision

| Criteria | Decision | Step |
| --- | --- | --- |
| Several providers active; stable owner identity; add-in with embedded copy; two embedded workbooks | D1, D2, D4 | 5 |
| Stopping or closing one leaves the other working | D4 to D8 | 5, 6 |
| Dead owner detected; only its reclaimable registrations taken | D3, D10 | 5 |
| `DP_RepairRuntime` scope defined and enforced | D10 | 5 |
| Shortcut policy stated and implemented; provider without the shortcut still works; no promise to restore an unknown binding | D4, D5 | 5 |
| Context-menu entries owner-aware; removal bounded | D7 | 3 |
| #53 intact; markers tell provider A from B; cleanup bounded; unrelated shape untouched | D8 | 4 |
| Timers provider-specific | D9 | 6 |
| Events and manager respect the provider scope | D4, D6 | 5 |
| Callback qualification reaches the intended project | #56, D2 | 5, 6 |
| Window resolution exact when captions match | D11 | 2 |
| Regressions listed in #14 | all | 6 |
