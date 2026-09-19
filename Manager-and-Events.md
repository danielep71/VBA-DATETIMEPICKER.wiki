# 🧠 Manager and Events

<p align="left">
  <img alt="Class" src="https://img.shields.io/badge/class-cDatePickerManager-6f42c1">
  <img alt="Events" src="https://img.shields.io/badge/events-Excel_Application-217346">
  <img alt="Role" src="https://img.shields.io/badge/role-orchestration-blue">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

---

`cDatePickerManager` is the controller that connects the Date / Time Picker to Excel's runtime context.

---

## 📌 Purpose

<p align="left">
  <img alt="Purpose" src="https://img.shields.io/badge/purpose-event_manager-217346">
  <img alt="Scope" src="https://img.shields.io/badge/scope-Application_level-orange">
</p>

The manager exists because workbook-level or worksheet-level event code would be too fragmented for a reusable DatePicker component.

The manager centralizes:

- worksheet selection changes
- worksheet value changes
- workbook activation/deactivation
- window activation/deactivation
- save/print/close boundaries
- stale UI cleanup
- in-grid icon refresh
- reentrancy protection
- coordination with Ribbon-triggered public API calls when they affect runtime state

---

## 🔌 Event hook model

<p align="left">
  <img alt="Hook" src="https://img.shields.io/badge/hook-WithEvents_Application-217346">
  <img alt="Risk" src="https://img.shields.io/badge/risk-EnableEvents_required-orange">
</p>

The manager stores a `WithEvents` reference to Excel Application. It can only receive callbacks when:

```vb
Application.EnableEvents = True
```

`M_Picker_EnsureManager` **preserves** the caller's event state and changes
nothing. The routine is parameterless: up to `v1.2.1` it carried an optional
`EventsDisabledByCaller` output flag, which has been removed. The same fact is
still reported through the `EventsDisabledByCaller` field of `DP_WriteResult`.

```text
M_Picker_EnsureManager must not alter Application.EnableEvents
```

A macro that has deliberately suppressed events keeps them suppressed across the
call. That does mean `gDP_Manager.Is_Hooked = True` while events are globally
disabled is a reachable state — the manager is hooked but receives no callbacks
until the caller restores events. That is the caller's decision to make, not the
component's.

`DP_RepairRuntime` is the only routine that deliberately re-enables events, and
it exists for exactly the case where something else left them off.

---

## 🧭 High-frequency selection policy

<p align="left">
  <img alt="Policy" src="https://img.shields.io/badge/policy-high_frequency-217346">
  <img alt="Icon" src="https://img.shields.io/badge/icon-hide_move_reuse-blue">
</p>

Selection changes can fire often. The manager should avoid expensive work whenever possible.

Grid icon policy:

```text
Eligible cell      → M_GridIcon_ShowOrMove
Non-eligible cell  → M_GridIcon_Hide
Feature disabled   → M_GridIcon_Remove
Hard boundary      → M_GridIcon_PurgeAll
```

This reduces flicker and avoids repeatedly deleting/recreating worksheet shapes.

---

## 🔁 Reentrancy guard

<p align="left">
  <img alt="Safety" src="https://img.shields.io/badge/safety-reentrancy_guard-217346">
  <img alt="State" src="https://img.shields.io/badge/state-Is_Busy-blue">
</p>

The manager uses a busy-state guard to avoid nested event handling. This matters because Excel events can cascade:

```text
Selection changes
    ↓
manager refreshes UI
    ↓
UI cleanup may touch workbook state
    ↓
Excel may raise another event
```

The guard should ensure only one manager refresh path runs at a time. It is
readable through `Is_Busy`.

### Public surface

The manager exposes a small, deliberate surface:

```text
Is_Hooked              the WithEvents reference is live
Is_Busy                a guarded refresh or teardown is running
Is_PickerLoaded        the form is loaded
PickerVisible          the form is loaded and visible
Should_ShowGridIcon    eligibility decision for one target cell
Handle_SelectionChange
Handle_WorksheetChange
Handle_WorkbookContextChange
Clear_AllDatePickerUI
Reset_DatePickerUI
```

The `Handle_*` routines are the entry points the event handlers delegate to,
which is what makes the eligibility and refresh logic testable without raising
real Excel events.

---

## 🧹 Hard-boundary events

<p align="left">
  <img alt="Boundary" src="https://img.shields.io/badge/boundary-save_print_close-orange">
  <img alt="Cleanup" src="https://img.shields.io/badge/cleanup-purge-blue">
</p>

The manager handles hard boundaries such as:

- `WorkbookBeforeSave`
- `WorkbookBeforePrint`
- `WorkbookBeforeClose`
- workbook/window deactivation
- sheet activation changes

Hard-boundary policy:

```text
Close modeless form if necessary
Stop transient timers if necessary
Remove or purge grid icons
Avoid blocking Excel shutdown/save/print
```

---

## 🔎 Date-cell detection

<p align="left">
  <img alt="Detection" src="https://img.shields.io/badge/detection-value_plus_format-217346">
  <img alt="Heuristics" src="https://img.shields.io/badge/heuristics-date_like-blue">
</p>

The manager can decide whether a grid icon should be shown using a combination of:

- actual cell date value
- date-like cell content
- number format that looks like a date
- target cell normalization
- active cell fallback

Private helpers include logic like:

```text
Is_CellDateValue
Is_CellDateFormatted
Is_DateFormatString
Normalize_FormatCodeForDateScan
Resolve_TargetCell
Try_GetActiveCell
Normalize_TargetCell
```

This design keeps eligibility logic outside the form.

---

## 🎛️ Interaction with Ribbon callbacks

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/Ribbon-callbacks_delegate_to_API-217346">
  <img alt="Manager" src="https://img.shields.io/badge/manager-not_Ribbon_owner-blue">
</p>

Ribbon callbacks should not own manager logic directly. They should call public API routines such as:

```vb
DP_Show
DP_RepairRuntime
DP_DemoSheet_Show
DP_DemoSheet_HideVeryHidden
```

The manager remains responsible for Application-level events and high-frequency worksheet context changes. Ribbon callbacks are user-facing entry points into the same runtime path.

---

## ✅ Manager checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-manager-brightgreen">
  <img alt="Reliability" src="https://img.shields.io/badge/reliability-event_safe-blue">
</p>

- ✅ manager is created by `M_Picker_EnsureManager`
- ✅ manager confirms it is hooked through `Is_Hooked`
- ✅ `Application.EnableEvents` is preserved during bootstrap and re-enabled only by `DP_RepairRuntime`
- ✅ selection refresh uses hide/move/reuse icon policy
- ✅ hard boundaries purge transient artifacts
- ✅ no UserForm layout logic is embedded in the manager
- ✅ `Class_Terminate` performs best-effort cleanup
