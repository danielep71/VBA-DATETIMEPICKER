# Provider coexistence design

**Status:** design for
[#14](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/14), target
`v1.4.0`. All steps of the delivery plan (section 6) are written.

**Decided by the maintainer on 2026-12-28:** the active host owns the keyboard
shortcut.

**Decided by the maintainer on 2026-12-30:** a workbook without a provider of its
own is served by the first registered add-in, otherwise by the first registered
provider. The same holds when no workbook is active.

**Revised on 2026-12-28 after the Excel probes** (section 5). Command bar
objects turned out to belong to one workbook window, so the registry moved
from a command bar to the Excel process (D1), and the context-menu rules are
stated per window (D7).

**Revised on 2027-01-02** ([#356](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/356)):
a provider removes its context-menu entry when the window is left, so no copy
stays in other windows (D7, W1 to W4).

This document fixed the ownership and arbitration model before any code was
written, as #14 requires. Each decision names the source it replaces and the
measured fact it rests on, and says how it was delivered. The
`ProviderCoexistence` suite checks the rules with one project and a simulated
second provider; the `TwoProviders` suite runs real copies (section 6).

## 1. Terms

| Term | Meaning |
| --- | --- |
| Provider | One loaded copy of the DatePicker VBA project: the add-in, or a workbook with the modules embedded. |
| Host | The workbook that contains the provider's VBA project (`ThisWorkbook` from inside it). |
| Registry | The process-wide record of the providers admitted in this Excel process. It replaces the single-owner lease. |
| Entry | One provider's record in the registry. |
| Token | The provider's runtime owner identity. It lives only in the Excel process. |
| Serving provider | The one provider that drives the shared interactive surfaces for a given workbook. |
| Legacy provider | A copy at `v1.3.0` or earlier, which knows only the single-owner lease. |
| Window | The top-level window of one workbook. Excel keeps a separate set of command bar objects for each (section 5). |

## 2. Where the code stands

| Surface | Today | Why it blocked coexistence |
| --- | --- | --- |
| Admission | `M_DP_Lease` keeps one entry for each provider in the process registry of `M_DP_Registry` (D1 to D3, delivered with step 5a) and admits several (step 5b). | Before step 5b a second copy was refused (#37). Before step 5a the owner token was on a temporary command bar, which is one copy per window (section 5). |
| Events | `cDatePickerManager` handles `Application` events for every workbook and shows the icon only where its provider serves (D4, delivered with step 5b). | Before step 5b two managers would both have reacted to the same cell. |
| Shortcut | `M_DP_Keyboard` binds `^+d` for the provider that serves the active workbook, and records it as the holder (D5, delivered with step 5b). | Before step 5b it cleared the key by key alone, whoever held it. |
| Context menu | `M_DP_ContextMenu` tags its entry `VBA_DATETIMEPICKER` and writes its owner token in `Parameter` (D7, delivered with step 3). | It no longer does. Before step 3 removal deleted every tagged entry of the active window, including another provider's. |
| Grid icons | `M_DP_GridIcon` stamps the owner token of the lease in the marker (`dp-owner-v1=`), and the token decides which icons a copy may delete (D8, delivered with step 4). | It no longer does. Before step 4 cleanup purged every DatePicker icon in every open workbook, and the show path took over another provider's icon. |
| Timers | `M_DP_Timer` registers `Application.OnTime` with a workbook-qualified callback (#27, #56). | It never did. Step 6 added the regression with two running clocks (D9). |
| Native window | `M_Window_GetUserFormHwnd` asks the form object for its own window. A caption search is the fallback and accepts one match in this process (D11, delivered with step 2). | It no longer does. Before step 2 the lookup took the first window with the caption, and two picker forms have the same caption. |
| Repair | `DP_RepairRuntime` cleans and rebuilds the registrations of the calling provider (D10, delivered with step 5b); `DP_ForceReleaseProviderLease` deletes the registry whoever is in it. | Before step 5b both were process-wide. |

## 3. Decisions

### D1. A provider registry replaces the single-owner lease

The registry is one environment variable of the Excel process,
`VBA_DATETIMEPICKER_RUNTIME_REGISTRY`, written and read with the Windows API
(`SetEnvironmentVariableW`, `GetEnvironmentVariableW`).

It is not kept on the lease command bar. A command bar object is looked up
through the active window, and each window holds its own copy (F1 and F2 in
section 5): a provider would read a different registry, or none, depending on
the workbook in front. The environment variable is one value for every
project and every window (R2), survives a VBA reset (P5), ends with the Excel
process as the temporary bar did, and costs 4.6 µs to read where a command
bar looked up by name, as the lease is read today, costs 37.5 µs (P7).

The value is a header followed by one record per admitted provider. Fields
are separated by `|` and records by `/`; neither character can appear in a
workbook name.

```text
v2|<generation>|<shortcut holder token, or empty>/<token>|<kind>|<host name>/...
```

- `<generation>` is a counter that every registry write increments (D6).
- `<token>` uses the existing generator (`M_Lease_NewOwnerId`).
- `<kind>` is `addin` when the host is an add-in, otherwise `workbook`.
- `<host name>` is `ThisWorkbook.Name`.

Records keep their creation order; the order is the registration order used
in D4.

VBA runs one procedure at a time in the Excel process, so a read followed by a
write of the variable is not interleaved with another provider's write. Every
write is still verified by re-reading, as the lease does today.

**Fail closed, as in #37.** A value that cannot be parsed, an unknown version,
a repeated token or a repeated host name make the registry *unverifiable*. An
unverifiable registry admits no one and is never modified or deleted by this
component, except by the operator's last resort (D10).

**Known trade-offs.**

- The variable holds workbook names. A process that Excel starts afterwards
  inherits a copy of Excel's environment, so it can read them. Nothing is
  written to disk and the variable ends with Excel. `VBA.Environ$` does not
  return it; the API does.
- The API is Windows only, like the native window code. Under the Mac compile
  guard admission stays exclusive: a second provider is refused.

Delivered with step 5a in `M_DP_Registry`, which stores and parses the value and
holds no policy. A registry
without entries is deleted, so its generation starts again from 1. An Excel
process started from Excel inherits the entries; those whose workbook is not
open there are dead and are removed by the first provider it admits.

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

Delivered with step 5a. The save is the `WorkbookAfterSave` event of the
provider's manager. A rename can also raise no event, as when a macro saves with
`Application.EnableEvents` off, so the name is also refreshed at workbook
activation, at a selection change and whenever the provider reads its lease.
Between such a rename and the first of these the provider looks closed to another
one that starts at that moment; that gap is accepted.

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

**Renamed while dormant.** A dormant provider cannot keep its host name
current, because D2 needs its code to run. When its host is saved under
another name before the provider is entered again, the entry names a workbook
that is no longer open, and a survivor classifies it as dead although the
project is still loaded. The first save of a new workbook is the common case.
No identity that survives a rename can be checked from another project
without running code in it or writing the token into the workbook, so the
case is accepted and bounded:

- The entry is removed. The provider registers again, with a new token, the
  next time it is entered; it cannot re-adopt the old entry, whose name it no
  longer has.
- Its context-menu entry and its icons carry the old token, which is then in
  no entry. They are reclaimable under D7 and D8, and the provider rebuilds
  them when it serves its host again.
- Until then rule 2 or 3 of D4 gives its host to another provider, as for any
  workbook without a provider of its own.

Nothing that runs is disturbed, and nothing is lost that the provider does
not rebuild. The untouchable guarantee of the table therefore covers a dormant
provider only while its host keeps the name in its entry.

A provider never runs `Application.Run` against another provider to probe it.
A qualified call can open a closed file, and it would execute code in a project
whose state is unknown.

**Self re-adoption after a VBA reset.** A reset clears the token while the
registry keeps the entry (P5). `End` in one project resets the module state of
every loaded project, so all providers become dormant together. When a
provider with no token finds an entry whose
host name equals its own `ThisWorkbook.Name`, that entry can only be its own
earlier registration, or one left by a dead host of the same name; no other
loaded project can have that name. The provider adopts the entry and its token.
A provider whose host was renamed while it was dormant finds no such entry and
registers as new (see above).
Its icons and its context-menu entry are then its own again, with no orphan
left behind. This replaces today's policy of refusing until Excel is restarted.

**Vanished registry.** The path added for #113 stays: a provider that holds a
token and finds no registry re-registers silently. Since step 4 it does so with
the token it holds, so its context-menu entry and its icons stay its own. With
the registry in the process this happens only after the operator's last resort
(D10).

Delivered with step 5a, under exclusive admission. A provider that is refused
only reads: a dead entry is removed by the provider that is admitted in its
place. Re-adoption happens whenever ownership is read, so `DP_Stop`,
`DP_RepairRuntime` and the settings setters work after a reset without a new
start.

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

Delivered with step 5b. `M_Registry_IndexOfServing` holds the rule and
`M_Lease_ServesWorkbook` applies it for the calling provider, which must have an
entry. The answer is computed at each use and not cached. An open picker belongs
to the provider that opened it, so that provider refreshes or closes it whatever
workbook is selected.

### D5. Shortcut: the active host owns it

`Application.OnKey` has one binding per key and no getter.

- The provider serving the active workbook binds `^+d` to its own qualified
  callback and records its token as the shortcut holder in the registry header.
- A hand-off is an overwrite: the new serving provider binds the key. The
  previous holder does nothing on deactivation, so there is no moment in which
  one provider clears a key the other has just bound.
- A provider clears the key (stop, host close, shortcut disabled by setting)
  only when the registry names it as the holder, and then clears the
  holder. Another serving provider binds again at its next reconciliation (D6).
- A holder token that belongs to a dead entry stays in the header when the entry
  is removed. The key is still bound to a workbook that closed, and pressing it
  would open the file again. The provider serving the active workbook therefore
  takes the key over or clears it.
- A provider whose `EnableKeyboardShortcut` setting is off never binds. When
  it becomes the serving provider of the active workbook and the registry names
  another provider as the holder, it clears the key and the holder: the
  setting of the serving provider wins. This and the overwrite above are the
  only cases in which a provider changes a registration it did not make, and
  they are the arbitration itself: the key is one slot shared by the whole
  process.

Every provider's manager receives the activation event, and not in an order
that follows the workbook: in the probe the same project's handler ran first
whichever workbook was activated (P3). The rules above do not depend on the
order, because at an activation only the provider that serves the newly active
workbook touches the key. In four presses, with the active workbook
alternating between two projects, the key reached the active workbook's own
project every time (P4).

An `Application.OnKey` assignment made by other code is never restored. The
component cannot read it, so clearing means returning the key to Excel's
default. This limit is documented, not worked around.

Delivered with step 5b, with two additions. Each provider also remembers the
callback it bound: after a Save As the callback names the old file and the key is
bound again, and after a deleted registry the provider can still release its key.
A provider whose shortcut is off clears the key at its start only when a provider
had bound it; before, it cleared the key always.

### D6. Reconciliation

Each provider has its own manager and receives every `Application` event. At the
events below it brings its own registrations in line with D4:

| Event | Work |
| --- | --- |
| Workbook activation; save of its own host | Full reconciliation |
| Selection change | Dead entries are removed; then the same, only when the registry text differs from the one seen last |
| Right-click | The context-menu entry of the active window (D7) |
| Window deactivation | The provider's context-menu entry is removed (D7) |
| Double-click ([#99](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/99)) | None. The provider that serves the workbook opens its picker if its own setting allows it; the others leave the event alone |
| Its own start, repair and settings changes | Its registrations, as before |

A full reconciliation refreshes the host name in the entry, registers again if
the entry vanished, removes dead entries and applies D5. If the provider does not
serve the active workbook, it also deletes its grid icon, because a hidden icon
would still hold the icon name on that sheet. It never touches another provider's
registrations, except the shortcut key as D5 states.

The context menu is not part of it. An entry can be added only while its window is
active, and the right-click is the moment that counts.

A provider that starts while another one shows its icon can need one more
selection: the icon already on the sheet goes at the other provider's next event.

A provider whose host closes without `DP_Stop` does not change the text. A
selection therefore removes dead entries before it compares, so the survivor
takes over the shortcut without waiting for a workbook activation.

Delivered with step 5b in `M_Lifecycle_Reconcile`. A selection reads the
environment variable a few times, at 4.6 µs for one read (P7), and looks up the
hosts of the other providers.

The `TwoProviders` suite times the selection path as a whole: 50 real selections
between two date cells and 50 between two blank cells, with no provider, one and
two. Each average is in the details of its result row, so every certified run
keeps the numbers of its machine. A row fails above 250 ms, which only catches a
delay a user would notice. The #243 baseline measured the opening of the picker,
not a selection, so it is no reference here; the run without a provider is.

### D7. Context menu

The legacy tag `VBA_DATETIMEPICKER` stays. Each entry also carries its
provider's token in `Parameter`.

`Application.CommandBars` reaches only the **active window's** `Cell` and
`List Range Popup` menus. An entry exists in the window where it was added, and
a window created while that one is in front gets its own copy; deleting it in one
window leaves the others as they were (F1, F2 and W2). The reference returned
when an entry was added keeps working from any window (W3).

- A provider adds, finds and removes only the entry with its own token.
- It keeps a reference to the entries it added. When a window is left it deletes
  them through the references, and deletes the copy in the window that came to
  the front. At most one window has an entry of a provider.
- It adds no entry while no window is open. Every window opened later would get a
  copy (F3). The first right-click adds it.
- At right-click the serving provider ensures its entry in the window that is
  right-clicked and the others remove theirs from it, so one entry is shown.
  This is the moment the menu is built. An entry of its own that is already there
  is replaced, so that its reference is known.
- An entry whose token belongs to a dead entry, to no entry, or that has no
  token, is reclaimable in the window where it is found, by any provider. An
  entry without a token can only be a leftover of a legacy provider.
- After a VBA reset a dormant provider cannot remove its entry, so two entries
  can be visible until it is entered again. That state is accepted and
  documented; both entries work.

**Copies in other windows.** Until [#356](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/356) a
provider that stopped could remove its entry only from the active window. Copies
in other windows stayed clickable, and a click after the workbook had closed made
Excel open it again. `v1.3.0` shows this after `Ctrl + N`. The references remove
the cause. Two cases remain, because no event is raised or no reference is left:

- a workbook added while `Application.EnableEvents` is off keeps its copy;
- after a VBA reset the references are gone, and the entry in a window that is not
  active stays.

Both stay until a right-click in that window, or until Excel closes.

Delivered with step 3 under exclusive admission, and with step 5b for several
providers. The rule on removal is in one place for the menu, the icons and the
shortcut, `M_Lease_MayRemove`:

- a provider may always remove what carries its own token;
- it may remove anything else only when no live entry has the token;
- while a legacy provider shows its lease and the calling provider has no entry,
  it removes nothing else, because what has no known token can belong to that
  legacy provider;
- with an unverifiable registry it removes nothing else.

At right-click the serving provider applies its setting to that window: enabled,
it replaces leftovers and its own entry with a new one, which names its workbook
as it is called now, also after a Save As; disabled, it clears its entry. The
`ContextMenuResync` and `ProviderCoexistence` suites represent the other copy by
its token and its entries.

### D8. Grid icons

The carrier does not change (`dp-owner-v1=<token>` in the alternative text).

- Icons are stamped with the registry token only. No icon is created before
  admission, so the separate session token that icons had before step 4 is
  gone.
- *Mine* means the marker token equals this provider's token. Show, move, hide
  and delete act on *mine* only.
- *Reclaimable* means a product-owned icon (#53 predicate, unchanged) whose
  token is not in the registry, or a legacy v0 icon. Any provider may delete it.
- An icon with another registered token is untouchable.
- A shape named `DP_GridIcon` with no valid marker stays foreign and untouched.
- When the serving provider of a workbook changes, the previous one deletes its
  own icon there at its next reconciliation.

Delivered with step 4 under exclusive admission, and with step 5b for several
providers. The rule on removal is the one of the context menu (D7):

- a provider does not report the icon of another running provider as a failed
  cleanup;
- it creates an icon only in a workbook that it serves;
- it reuses only its own icon. A leftover on the target sheet is deleted and
  replaced;
- a vanished lease is claimed again with the token the provider still holds. The
  lease bar is one copy per window (F1), so a new token there would have made
  the provider's own icons look like another copy's.

**After a VBA reset** the provider adopts its entry and its token again (D3), so
its icon is its own again and saving or printing removes it. Between step 4 and
step 5a it could not prove its lease, and the icon stayed on the sheet.

The `GridIcon` and `ProviderCoexistence` suites represent the other copy by its
token and its icons.

### D9. Timers

The mechanism does not change: every registration already names this
provider's qualified callback, and the bookkeeping is module state of one
project. The work was a regression that runs two clocks and stops one.

Delivered with step 6. Two real copies each start a clock; one runs `DP_Stop`;
then the other cancels its own registration. Excel refuses to cancel a
registration that does not exist, so the confirmed cancellation proves that the
stop of the first copy left it alone. Both copies also have the picker form
loaded, and only the form of the copy that stops is unloaded.

A survivor never cancels another provider's `OnTime` registration: it cannot
know the exact time and procedure. A registration left by a host that closed
without teardown is outside what a survivor can repair, and is recorded as a
known limit.

### D10. Stale ownership and repair

| Resource of a dead entry | Reclaimed by | How |
| --- | --- | --- |
| Registry entry | Any provider, at its next reconciliation | Remove the record. |
| Shortcut holder | The provider serving the active workbook | Bind its own callback, or clear the key if its shortcut is off. |
| Context-menu entry | Any provider, at a right-click or a repair, in the active window only (D7) | Delete the entry with the dead token. |
| Grid icons | Any provider, when it shows its icon on that sheet or purges the workbook | Delete. |
| `OnTime` registration | No one | Known limit (D9). |
| Picker form and window | No one | They die with their project. |

`DP_RepairRuntime` is scoped to the calling provider: it cleans and rebuilds
that provider's registrations, keeps its entry, and reclaims what the table
allows. It never touches a live or dormant provider. Delivered with step 5b.

`DP_ForceReleaseProviderLease` keeps its name and stays the operator's last
resort. It deletes the whole registry, as it deletes the whole lease today,
and the legacy lease bar of the active window (D12).
Live providers come back through the vanished-registry path at their next
event; dormant and dead ones do not. The registration order can change, and
with it the provider chosen by rules 2 and 3 of D4.

### D11. Native window identity

`M_Window_GetUserFormHwnd` stays the only resolver. It must return the window
of the form instance it was given, never the first window with that caption.

- First: ask the form object itself for its window
  (`IUnknown_GetWindow` in `shlwapi`), which needs no caption and no search.
  The answer is accepted only when the window has a UserForm frame class.
- Fallback: enumerate the top-level windows of the `ThunderDFrame` and
  `ThunderXFrame` classes that belong to this process and carry the caption.
  Exactly one match is accepted. More than one returns 0, and every caller
  already treats 0 as "no native operation".
- The caption is never changed (#3).

Delivered with step 2. The `WindowIdentity` suite loads two instances of the
picker form, which share one caption, and checks both paths.

### D12. Mixed versions

Legacy providers stay exclusive; coexistence is between `v1.4.0` and later.
A legacy provider knows only the lease bar, and the lease bar is one copy per
window (F1 and F2). The rule is therefore best effort, and running a legacy
copy together with a `v1.4.0` copy stays unsupported.

| First in the process | Second | Result |
| --- | --- | --- |
| Legacy (holds the legacy lease) | `v1.4.0` | `v1.4.0` is refused when the legacy lease is visible from the window that is active at its start. |
| `v1.4.0` | Legacy | A `v1.4.0` provider keeps a lease bar that a legacy copy reads as held by another owner, in each window where it reconciles. The legacy copy refuses itself when it starts from such a window. |

Delivered with step 5a. The lease bar keeps its name and its owner control, whose
text is `v2|<token>`. A legacy copy compares the whole text and finds another
owner; a `v1.4.0` copy recognizes the prefix as its own. A bar with any other
text, or without a readable owner, counts as a legacy lease. Only a provider that
is not in the registry looks for one, and every admission check adds the bar to
the active window when it has none.

In both rows a start from a window that does not show the other side's bar is
not refused. The same gap may exist today between two legacy copies; that is
to be checked on the product and tracked in its own issue.

The last `v1.4.0` provider to stop deletes its lease bar from the active
window. A copy of the bar left in another window can refuse a legacy copy
started from there until Excel closes; `DP_ForceReleaseProviderLease` run from
that window removes it.

## 4. What stays as it is

- #53 product-level ownership of grid icons, and its fail-closed handling of
  unrelated shapes.
- #37 fail-closed admission: an unverifiable registry is never treated as free.
- #50 transactional cleanup, now bounded to the calling provider.
- #26 settings namespaces. Two providers with the same namespace share their
  saved settings; that is persistence, not runtime ownership.

## 5. Facts measured in Excel

Measured on 2026-12-28 in Excel 16.0 build 20625, 64-bit, with throwaway
probe modules that are not part of the repository. The raw lines are in #14.
They label the runs 32-bit: the bitness check of the probes was wrong, and
the same Excel reports 64-bit in its About dialog and in the regression run.

| # | Question | Result | Decision |
| --- | --- | --- | --- |
| P1 | Does `IUnknown_GetWindow` return the UserForm window? | Yes on 64-bit, by name and by ordinal, with two forms of two projects sharing one caption (`FindWindow` saw two frames). The `WindowIdentity` suite confirms it for a form that is loaded and not shown. 32-bit Office has not been run. | D11 |
| P2 | Does `Application.Workbooks(name)` resolve an installed add-in and a hidden workbook, and is the name unique? | Yes. Installed add-ins resolve by name but are not returned when `Workbooks` is enumerated. A second file with the same name is refused. | D2, D3 |
| P3 | Does every provider's manager receive `Application` events while another workbook is active? | Yes, activation and selection. The order of the handlers does not follow the workbook. | D5, D6 |
| P4 | Does an `OnKey` binding made inside a `WorkbookActivate` handler take effect, and does a second project's binding replace it cleanly? | Yes. In four presses, with the active workbook alternating between two projects, the key reached the active workbook's own project every time. | D5 |
| P5 | What survives a VBA reset? | `End` in one project emptied the module state of all three projects. The environment variable kept its value. An `Application.OnTime` registration made before the reset still ran. | D3 |
| P6 | When the workbook that created the bar closes, do the bar and the other providers' controls survive? | Superseded by F1 and F2. | D1, #113 |
| P7 | What does one read cost? | A command bar looked up by name, as the lease is read today: 37.5 µs; scan of its controls by tag: 38.4 µs; environment variable: 4.6 µs. | D6 |

Facts the probes added:

| # | Fact | Decision |
| --- | --- | --- |
| F1 | A temporary command bar and a temporary control on the `Cell` menu are reached only through the window that was active when they were created, and through windows created afterwards. Created with workbook W1 active, they were not found with W2 or the probe workbook active. Hiding W1's window or setting `IsAddin = True` made them unreachable; undoing either made them reachable again with the value intact. | D1, D7, D12 |
| F2 | A window created afterwards holds its own copy. A value changed from the later window did not change in the first, and deleting both objects from the later window left them in the first. | D7, D12 |
| F3 | Objects created while no window was visible were found from the windows shown or created afterwards. | #113 |
| R2 | One environment variable of the process was written by two projects and read by a third, each with a different workbook active. `VBA.Environ$` does not return it. | D1 |

The probes of [#356](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/356) added, on
2027-01-02 in Excel 16.0 build 20625:

| # | Fact | Decision |
| --- | --- | --- |
| W1 | When Excel raises `WindowDeactivate` and `WorkbookDeactivate`, `Application.CommandBars` already reaches the menus of the next window. The entry in the window that was left cannot be found any more. | D7 |
| W2 | A new workbook or a second window of the same workbook takes its copy from the window that was in front, both with `Workbooks.Add` and with Excel's own **New** command. The copy is there before the first event. | D7 |
| W3 | A reference to an entry can be read and deleted while another window is active. Once its window or workbook is closed, it raises error 424 and does no harm. | D7 |
| W4 | One pass over the menus of a window takes about 1.2 ms. | D7 |

F1 to F3 are a likely cause of #113, where the lease bar and the right-click
entry were found missing and the actor stayed unknown. That link is not
verified on the product.

Not measured: P1 on 32-bit Office. D11 keeps its fallback for it.

## 6. Delivery plan

Each step is one pull request into `release/v1.4.0` and is safe to release on
its own. Admission stayed exclusive until step 5b, so the refusal model was not
weakened before every surface was owner-aware. Step 5 was split when it was
written: the registry is useful by itself, because it ends the lockout after a
VBA reset, and it is easier to verify while one copy runs.

| Step | Content | Coexistence visible |
| --- | --- | --- |
| 1 | This design, with the probes of section 5 run on the maintainer's Excel and recorded in #14. | No |
| 2 | Instance-exact window resolution (D11). | No |
| 3 | Owner token on the context-menu entry; removal bounded to the provider's own entry in the active window (D7). | No |
| 4 | Token-equality grid ownership and the reclaim rule (D8). | No |
| 5a | Registry in the process, liveness, self re-adoption and mixed-version rule (D1 to D3, D12). | No |
| 5b | Serving rule, reconciliation and shortcut holder (D4 to D6); repair scope (D10). Admission opens to several providers. | Yes |
| 6 | Two-provider regression (add-in with embedded copy, two embedded workbooks, stop, close and reset of either one), timer isolation (D9), timing of the selection path (D6), documentation and Wiki notes. | Yes |

Step 6 needs a second and a third test host in one Excel instance. No build
tooling was added for them: the `TwoProviders` suite saves three copies of the
workbook it runs in, opens them beside it and calls them by name. The project
under test steps aside and only watches, so the copies are the only providers.
The suite is part of the standard pack, so it also runs inside both release
packages; in the add-in package the add-in copy is a real `.xlam`. In a source
run it is an `.xlsm` copy whose `IsAddin` property is set. Its cost in release
time is tracked with #349.

It runs these two sessions, with real selections and workbook activations:

- two workbooks with a copy; the second one stops and starts again; the first
  one closes without `DP_Stop` while it shows its icon and holds the shortcut;
- an add-in and a workbook with a copy; each is repaired beside the other; the
  add-in stops and starts again; the workbook stops and closes; the add-in stops
  last.

Outside the suite, and checked by hand: a VBA reset, because it stops the code
of every project including the harness; a real key press; two visible pickers
with running clocks; **Save As** of a workbook with a copy. The right-click is
called as its event handler calls it, since no macro can raise the event.

## 7. Acceptance criteria of #14, by decision

| Criteria | Decision | Step |
| --- | --- | --- |
| Several providers active; stable owner identity; add-in with embedded copy; two embedded workbooks | D1, D2, D4 | 5a, 5b |
| Stopping or closing one leaves the other working | D4 to D8 | 5b, 6 |
| Dead owner detected; only its reclaimable registrations taken | D3, D10 | 5a, 5b |
| `DP_RepairRuntime` scope defined and enforced | D10 | 5b |
| Shortcut policy stated and implemented; provider without the shortcut still works; no promise to restore an unknown binding | D4, D5 | 5b |
| Context-menu entries owner-aware; removal bounded | D7 | 3 |
| #53 intact; markers tell provider A from B; cleanup bounded; unrelated shape untouched | D8 | 4 |
| Timers provider-specific | D9 | 6 |
| Events and manager respect the provider scope | D4, D6 | 5b |
| Callback qualification reaches the intended project | #56, D2 | 5b, 6 |
| Window resolution exact when captions match | D11 | 2 |
| Regressions listed in #14 | all | 6 |
