# 🧩 Public API

<p align="left">
  <img alt="API" src="https://img.shields.io/badge/Api-Public_macros-217346">
  <img alt="Scope" src="https://img.shields.io/badge/Scope-Module_level-blue">
  <img alt="Module" src="https://img.shields.io/badge/Module-M_DatePicker-6f42c1">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

---

This page summarizes the public routines most users and integrators should call. Internal helpers are intentionally omitted unless they are useful for lifecycle or troubleshooting.

---

## 🚀 Startup and repair

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/Category-Startup-217346">
  <img alt="Events" src="https://img.shields.io/badge/Events-Manager_hook-blue">
</p>

### `DP_Start`

Starts the DatePicker runtime:

- **claims the one-provider lease**
- ensures settings are loaded
- ensures the manager exists and is hooked
- synchronizes right-click menu integration
- synchronizes keyboard shortcut integration
- pre-creates the hidden grid icon for faster reuse
- refreshes the current selection context

The lease is claimed **before** any application-wide registration. A copy that
registered first and discovered the conflict afterwards would already have
displaced the owner's keyboard shortcut.

If another copy owns the session, `DP_Start` explains and exits without touching
anything.

Use from:

```vb
Workbook_Open
Auto_Open
manual startup macro
add-in startup
```

If this deployment needs its own persisted settings, call
`M_Settings_SetNamespace` **before** `DP_Start`, which loads them.

### `DP_ForceReleaseProviderLease`

Releases the one-provider lease regardless of ownership.

Ownership is proved by a token held in VBA module state, while the lease itself
lives for the Excel process. Resetting the VBA project — or re-importing a module
— destroys the token and leaves the lease, after which the DatePicker cannot
prove it owns what it created and every entry point refuses.

```vb
DP_ForceReleaseProviderLease
```

Use it only when you know no other copy is running. Releasing a lease a live copy
still owns lets a second copy acquire one, which is the configuration the lease
prevents. Restarting Excel achieves the same thing without the risk, because the
lease is temporary.

### `M_Picker_EnsureManager`

Canonical manager bootstrapper. It is the one place that ensures the global manager exists and has a valid Application event hook.

It **preserves** the caller's `Application.EnableEvents` state rather than
enforcing one:

```vb
Public Sub M_Picker_EnsureManager()
```

The routine is parameterless. Up to `v1.2.1` it carried an optional
`EventsDisabledByCaller` output flag; that parameter has been removed. The same
fact is still reported, through the `EventsDisabledByCaller` field of
`DP_WriteResult`, which is where a caller that needs it should read it.

A hooked manager cannot receive Excel callbacks while events are disabled, but
restoring them is the caller's decision. `DP_RepairRuntime` is the only routine
that deliberately re-enables events.

Its reachability from Alt+F8 is present technical exposure rather than a
supported design pattern;
[#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25) will classify
this surface.

### `DP_Stop` and `DP_RepairRuntime` verify ownership

Both decline unless the caller can prove it owns the lease. Refusing a second
copy at startup would protect nothing while its shutdown still removed the
owner's registrations.

`DP_Stop` has one narrow reclaim path
([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113),
[#115](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/115)): a copy that
still holds its owner token but whose lease bar has vanished, leaving the lease
free, first reclaims it silently and then stops as the owner. A lease held by
another copy, or unreadable, is never taken. A stop that still cannot prove
ownership touches nothing, shows no message — it usually runs at Excel exit —
and writes one line to the Immediate window. `DP_RepairRuntime` has no such
path.

`DP_Stop` releases the lease last, and only when critical cleanup is proven
clean. Teardown attempts every cleanup step even after one fails, and a lease-bar
deletion that cannot be verified retains the local ownership token rather than
discarding it — so a failed shutdown does not surrender the proof a later retry
needs.

Startup is deliberately asymmetric. A **fresh** `DP_Start` that fails rolls back
its own work and releases the lease it acquired. A **repeated** `DP_Start` into a
runtime that already owned the lease preserves that runtime instead, because
rolling back would dismantle something already serving the user, and it never
releases a lease that pre-existed the call.

`DP_RepairRuntime` never releases the lease: repair means the same provider
continues to own the session.

### `DP_RepairRuntime`

Repairs runtime state after interrupted macros, disabled events, stale manager state, or stale grid icons.

Use when:

- the in-grid icon stopped moving
- right-click entry does not appear after import
- Excel events were disabled by another macro
- demo workbook state became stale

> [!IMPORTANT]
> `DP_RepairRuntime` verifies ownership first and refuses a caller that cannot
> prove it owns the lease. It repairs a runtime you still own; it does not
> reclaim one you lost.
>
> After a **VBA project reset** or a module re-import, the token proving
> ownership is gone while the lease survives, so repair refuses. That case needs
> `DP_ForceReleaseProviderLease` followed by `DP_Start`, or simply restarting
> Excel — see `DP_ForceReleaseProviderLease` above.
>
> The same applies after a completed `Workbook_BeforeClose`: `DP_Stop` has
> already released the lease, so use `DP_Start`.

### `DP_Preload`

Loads `UF_DatePicker` once and keeps it hidden so the first real open is instant. This is a **best-effort startup optimization** — if preload fails it is suppressed through a fail-safe path and never blocks normal use.

Internally it:

- ensures DatePicker settings and manager infrastructure are available
- loads the form and hides it defensively when the load succeeds

Use from:

```vb
Workbook_Open      ' after DP_Start, to warm the form
manual startup macro
```

Pair with `DP_Hide` to keep the form warm between uses instead of fully closing it.

---

## 🖱️ Opening and closing

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/Category-Open_close-217346">
  <img alt="Form" src="https://img.shields.io/badge/Form-Modeless-blue">
</p>

### `DP_Show`

Shows `UF_DatePicker` modelessly using `ActiveCell` as the initial context. If the active cell contains a valid date, the picker opens on that date. Otherwise, it opens on today.

### `DP_Click`

Public callback entry point for UI integrations such as:

- context menu item
- worksheet shape
- in-grid icon

It delegates to `DP_OpenForActiveCell`. The keyboard shortcut is not routed
through `DP_Click`: `Application.OnKey` binds `Ctrl + Shift + D` to
`DP_OpenForActiveCell` directly.

`DP_Click` is `Public` so Excel UI surfaces can call it. It is not part of the
README's primary consumer API, and the classification of this callback surface
is open under [#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25);
host code should call `DP_Show`.

### `DP_OpenForActiveCell`

Thin public helper intended for explicit ActiveCell-based open actions. It is
the `Ctrl + Shift + D` callback and delegates to `DP_Show`.

### `DP_Close`

Closes the DatePicker form and performs related form/timer cleanup.

### `DP_Hide`

Hides the DatePicker form instead of unloading it, keeping it loaded and **available for fast reuse**. Use it where you previously relied on a full close but want the next open to be instant.

`DP_Hide` complements `DP_Preload`: preload warms the form, `DP_Hide` keeps it warm. Use `DP_Close` when you do want the form torn down and timers cleaned up.

---

## 📅 Write-back actions

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/Category-Write_back-217346">
  <img alt="Date" src="https://img.shields.io/badge/Date-Today-blue">
  <img alt="DateTime" src="https://img.shields.io/badge/Datetime-Now-orange">
</p>

### `DP_Today`

Writes today's date without time to the current target.

### `DP_Now`

Writes today's date with the current system time.

### `DP_FillTableColumn`

```vb
Public Function DP_FillTableColumn( _
    ByVal ValueToWrite As Date, _
    Optional ByVal ConfirmFill As Boolean = True, _
    Optional ByVal OverwriteFormulas As Boolean = False) As DP_WriteResult
```

Writes one date to every cell of the Excel Table data column containing the
selection.

This is the **only** entry point that fills a whole table column. Selecting a
single table cell and picking a date writes that one cell — table expansion is
opt-in, not the default. `ConfirmFill` describes the resolved scope before
writing:

```text
Fill 247 cells in Trades[Expiry Date] with 25-Aug-2026?
```

The predicted count is compared against `AttemptedCount` afterwards, not against
`WrittenCount`. A fill that preserves three formulas targeted 247 cells and wrote
244, which is a correct prediction and a legitimate partial write. A mismatch
against `AttemptedCount` means the target changed between preview and
application.

### `M_Picker_SelectDate`

Bridge used by the form when the user selects a date. Validates date policy and
delegates write-back.

### `M_WriteBack_Apply`

```vb
Public Function M_WriteBack_Apply( _
    ByVal iType As DP_WriteAction, _
    Optional ByVal NoTableGrow As Boolean = True, _
    Optional ByVal OverwriteFormulas As Boolean = False) As DP_WriteResult
```

The write-back engine. Resolves the target, writes, classifies every cell, and
returns the outcome. It displays nothing: deciding whether a human is told about
a partial write belongs to the entry point that was invoked.

Bare-call syntax still compiles, so a caller that ignores the result behaves as
before.

---

## 📊 `DP_WriteResult`

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/Category-Write_result-217346">
  <img alt="Kind" src="https://img.shields.io/badge/Kind-Public_Type-blue">
</p>

Returned by `M_WriteBack_Apply` and `DP_FillTableColumn`.

```vb
Public Type DP_WriteResult
    AttemptedCount              As Double
    WrittenCount                As Double
    LockedSkippedCount          As Double
    LockedSkippedAddresses      As String
    FormulaSkippedCount         As Double
    FormulaSkippedAddresses     As String
    FailedCount                 As Double
    FailedAddresses             As String
    ResolvedTargetAddress       As String
    ExpandedToTableColumn       As Boolean
    TableName                   As String
    ColumnName                  As String
    AreasCount                  As Long
    EventsDisabledByCaller      As Boolean
    TechnicalFailureOccurred    As Boolean
    TechnicalFailureStep        As String
    TechnicalFailureNumber      As Long
    TechnicalFailureDescription As String
End Type
```

> [!NOTE]
> Through `v1.2.0` this page omitted `FailedCount` and `FailedAddresses` from the
> listing while the invariant below referred to `FailedCount`. Both fields existed
> in the source throughout; only the documentation was incomplete.

A result that completed satisfies:

```text
AttemptedCount = WrittenCount + LockedSkippedCount
               + FormulaSkippedCount + FailedCount
```

Every cell increments exactly one term, so the invariant holds by construction
rather than by arithmetic.

A result that stopped early does **not**. See *Technical failure* below.

The three non-written classifications are deliberately distinct:

```text
LockedSkipped    protected locked cell; unlock or unprotect the sheet
FormulaSkipped   policy decision the caller can reverse with OverwriteFormulas
Failed           the cell could not be written at all, and no option changes that
```

An array-formula cell is a **failure**, not a formula skip. Excel declines those
writes silently through the object model, so they are refused before the attempt.

Addresses are worksheet-qualified, in the form `SheetName!A1`. Each address list
is capped at 25 entries. Counts stay exact however long the list gets.

The cap is applied **per write operation**, not per target area, and
independently per outcome category: locked, formula-skipped and failed each
retain up to 25 addresses across the whole operation, however many areas it
spans.

The structured address fields contain worksheet addresses only. Up to `v1.2.1` a
list that exceeded the cap ended with a trailing ellipsis inside the field
itself; that sentinel is gone. When a category retains fewer addresses than it
classified, the shortfall is reported in the human-readable description instead,
so a consumer parsing the address fields never has to strip a marker out of them.

`WrittenCount` counts cells that reported a successful write. It is never derived
by subtracting skips from the attempted count, because that treats anything which
did not raise as written — and Excel does not always raise.

### Technical failure

An unexpected error inside the write engine is reported through the result rather
than losing everything observed before it:

```text
TechnicalFailureOccurred      an unexpected error stopped the operation
TechnicalFailureStep          the step it happened in
TechnicalFailureNumber        the original error number, preserved
TechnicalFailureDescription   the original description, preserved
```

The rule is whether any cell has produced an outcome — written, locked-skipped,
formula-skipped or failed. If none has, the original error is raised, because
nothing is lost by raising. If one has, the workbook may already have been
mutated, so the facts are returned and the failure travels in the result.

Population stops at the first technical failure. The areas it stopped short of
are never attempted and are therefore absent from `AttemptedCount`, so such a
result is **bounded** rather than balanced:

```text
WrittenCount + LockedSkippedCount + FormulaSkippedCount + FailedCount
    <= AttemptedCount
```

Because the counts alone can then look complete, do not infer the failure from
them — read `TechnicalFailureOccurred`. `M_WriteBack_ReportShortfall` reports it
for interactive callers, and `M_WriteBack_DescribeShortfall` names the step.

---

## 🧾 Formula protection

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/Category-Write_policy-6f42c1">
  <img alt="Default" src="https://img.shields.io/badge/Default-Formulas_preserved-217346">
</p>

Formula cells are preserved by default:

```text
cell is empty                        written
cell holds a literal value           written
cell holds a formula                 preserved and reported
cell holds a date-returning formula  preserved and reported
OverwriteFormulas:=True supplied     formulas written
```

A formula that evaluates to a date is still a formula. Replacing a displayed date
does not imply deleting what produced it.

`OverwriteFormulas` is a procedure parameter, never a persisted setting, and no
default UI path enables it.

---

## ⚙️ Settings setters

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/Category-Settings_setters-6f42c1">
  <img alt="Persistence" src="https://img.shields.io/badge/Persistence-Registry_backed-217346">
</p>

### Persistence scope

By default every deployment under one Windows account shares a single registry
location, so two workbooks that never run at the same time can still change each
other's preferences.

```vb
M_Settings_SetNamespace "TreasuryTool"   ' before anything loads settings
?M_Settings_GetNamespace()               ' "" means the legacy shared scope
```

The namespace locks once settings are loaded; changing it afterwards is refused,
because values read from one namespace would then be written into another. A new
namespace starts from defaults — nothing is copied from the shared location,
because that would carry across the settings the namespace exists to separate.

Common setters:

```vb
M_Settings_SetFirstDayOfWeek vbMonday
M_Settings_SetFirstDayOfWeekText "Monday"
M_Settings_SetUseLocalNames True
M_Settings_SetEnableKeyboardShortcut True
M_Settings_SetUseWinAPI True
M_Settings_SetAllowOutsideMonthSelection True
M_Settings_SetHighlightWeekends True
M_Settings_SetCloseAfterSelection True
M_Settings_SetClockMode DP_ClockMode_Live
M_Settings_SetSizeMode DP_SizeMode_Normal
M_Settings_SetHolidayCallback "MyHolidayFunction"
M_Settings_SetShowRightClick True
M_Settings_SetShowGridIcon True
```

Setters generally update in-memory settings and persist through `M_Settings_Save`, depending on the routine's policy.

---

## 🔎 Settings getters

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/Category-Settings_getters-6f42c1">
  <img alt="Diagnostics" src="https://img.shields.io/badge/Diagnostics-Useful-blue">
</p>

Common getters:

```vb
M_Settings_GetFirstDayOfWeek()
M_Settings_GetUseLocalNames()
M_Settings_GetAllowOutsideMonthSelection()
M_Settings_GetFirstDayOfWeekText()
M_Settings_GetShowRightClick()
M_Settings_GetShowGridIcon()
M_Settings_GetEnableKeyboardShortcut()
M_Settings_GetUseWinAPI()
M_Settings_GetClockMode()
M_Settings_GetSizeMode()
M_Settings_GetHighlightWeekends()
M_Settings_GetCloseAfterSelection()
M_Settings_GetHolidayCallback()
```

---

## 🧹 Cleanup and integration helpers

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/Category-Cleanup-orange">
  <img alt="Artifacts" src="https://img.shields.io/badge/Artifacts-Context_menu_shortcut_icon_timer-blue">
</p>

Useful public cleanup helpers:

```vb
M_ContextMenu_Update
M_ContextMenu_Remove
M_KeyboardShortcut_Update
M_KeyboardShortcut_Remove
M_GridIcon_ShowOrMove
M_GridIcon_Hide
M_GridIcon_PreCreateHidden
M_GridIcon_Remove
M_GridIcon_PurgeAll
M_Timer_ApplyClockMode
M_Timer_Start
M_Timer_Stop
```

The live clock schedules each tick with an explicit delivery window,
`LatestTime = EarliestTime + 30 seconds`, so a registration that cannot be shown
to have fired can be shown to be dead. Cancellation matches the exact
`EarliestTime` and `Procedure` that were scheduled; one that fails retains that
registration rather than forgetting it, and refuses a restart until a stale
callback arrives, a retry cancellation succeeds, or the retained `LatestTime`
passes.

Because a tick that misses its window is dropped rather than delayed,
`M_Timer_EnsureHealthy(EntryPoint)` exists as a health-only bridge: it replaces
an expired registration exactly once and does nothing else. A healthy
registration produces no scheduling call at all.

Grid-icon helpers act only on shapes they can prove they own. The shape name
selects candidates; ownership is proven by a marker in `AlternativeText`:

```text
DatePicker Grid Entry Point                                     legacy
DatePicker Grid Entry Point | dp-owner-v1=<provider-token>      current
```

where the token must match `\d{14}-\d{8}-[0-9A-F]{1,8}`. A blank, malformed or
unknown-schema marker fails closed: the shape is never moved, resized, rebound,
re-marked or deleted, and creation refuses rather than promoting over it.

Policy:

```text
High-frequency selection refresh  → M_GridIcon_ShowOrMove or M_GridIcon_Hide
Feature disabled                 → M_GridIcon_Remove
Save / print / close / teardown  → M_GridIcon_PurgeAll
```

---

## 🧯 Recommended macro toolbar

<p align="left">
  <img alt="Recommendation" src="https://img.shields.io/badge/Recommendation-Developer_macros-brightgreen">
  <img alt="Demo" src="https://img.shields.io/badge/Demo-Useful-blue">
</p>

For demo or development workbooks, expose these macros on a small admin sheet:

```vb
DP_Start
DP_Show
DP_Close
DP_Stop
DP_RepairRuntime
DP_ForceReleaseProviderLease
```

This makes it easy to recover from interrupted tests and validate lifecycle
behavior.

> [!NOTE]
> `M_GridIcon_PurgeAll`, `M_ContextMenu_Remove` and `M_KeyboardShortcut_Remove`
> are deliberately absent from that list. They perform no ownership check,
> because they are the internals the lifecycle API calls once admission has
> already been proven. On an admin sheet they are one click away from letting a
> refused second copy strip the true owner's registrations. Reach for them only
> when diagnosing a specific problem by hand and you already know your copy owns
> the session — see [Workbook Lifecycle](Workbook-Lifecycle).


---

## 🎛️ Ribbon callbacks

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/Category-Ribbon_callbacks-217346">
  <img alt="Location" src="https://img.shields.io/badge/Location-Standard_module-blue">
</p>

RibbonX `onAction` callbacks must be public procedures in a standard VBA module.

| Procedure | Purpose |
|---|---|
| `Ribbon_ShowPicker` | Opens or refreshes the Date / Time Picker by delegating to `DP_Show` |
| `Ribbon_Reset` | Starts the runtime when no provider holds the lease, otherwise repairs it through `DP_RepairRuntime`; shows a success message only when the recorded outcome succeeded |
| `Ribbon_Demo` | Builds the `DATE PICKER DEMO` worksheet on first use, then toggles it |

`Ribbon_Demo` decides from the sheet's state **before** the sheet is ensured to
exist, because ensuring it builds it visible:

```text
absent before        → build, then show and activate
existed, hidden      → show and activate
existed, visible     → hide very hidden
```

`xlSheetHidden` and `xlSheetVeryHidden` are one pre-existing state for this
decision.

Callbacks should remain thin and should not duplicate DatePicker business logic.
The RibbonX `onAction` attributes must match these procedure names exactly.

---

## 📘 Demo sheet helpers

<p align="left">
  <img alt="Demo" src="https://img.shields.io/badge/Category-Demo_sheet-217346">
  <img alt="Visibility" src="https://img.shields.io/badge/Visibility-xlSheetVeryHidden-orange">
</p>

| Procedure | Purpose |
|---|---|
| `DP_DemoSheet_Show` | Shows and activates the demo sheet |
| `DP_DemoSheet_HideVeryHidden` | Hides the demo sheet using `xlSheetVeryHidden` |
Excel refuses to hide the last visible worksheet, so `DP_DemoSheet_HideVeryHidden`
resolves a safe non-demo visible sheet first and exits without hiding when none
exists. That resolution is internal and has no public entry point.

Recommended lifecycle:

```text
Workbook_Open        → DP_DemoSheet_HideVeryHidden
Ribbon_Demo          → build on first use, then toggle
Workbook_BeforeClose → DP_DemoSheet_HideVeryHidden
Workbook_BeforeSave  → do not hide demo sheet when AutoSave is used
```

---

## 🪟 Borderless drag helper

<p align="left">
  <img alt="Drag" src="https://img.shields.io/badge/Category-Borderless_drag-217346">
  <img alt="WinAPI" src="https://img.shields.io/badge/WinAPI-ReleaseCapture_SendMessage-blue">
</p>

| Procedure | Purpose |
|---|---|
| `M_Window_BeginUserFormDrag` | Starts native Windows drag movement for a borderless UserForm |
| `UF_Form_BeginDrag` | Public form method called by the label hook to delegate drag to the module helper |

The helper is best-effort and should silently exit when WinAPI capability is unavailable.
