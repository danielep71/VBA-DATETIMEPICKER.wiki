# 🧩 Public API

<p align="left">
  <img alt="API" src="https://img.shields.io/badge/api-public_macros-217346">
  <img alt="Scope" src="https://img.shields.io/badge/scope-module_level-blue">
  <img alt="Module" src="https://img.shields.io/badge/module-M_DatePicker-6f42c1">
</p>

> **Applies to:** `v1.2.0` &nbsp;·&nbsp; **Reviewed commit:** [`6435c91`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/6435c9170f1707a6269f2e307d158a0faf0cae21)

---

This page summarizes the public routines most users and integrators should call. Internal helpers are intentionally omitted unless they are useful for lifecycle or troubleshooting.

---

## 🚀 Startup and repair

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/category-startup-217346">
  <img alt="Events" src="https://img.shields.io/badge/events-manager_hook-blue">
</p>

### `DP_Start`

Starts the DatePicker runtime:

- ensures settings are loaded
- ensures the manager exists and is hooked
- synchronizes right-click menu integration
- synchronizes keyboard shortcut integration
- pre-creates the hidden grid icon for faster reuse
- refreshes the current selection context

Use from:

```vb
Workbook_Open
Auto_Open
manual startup macro
add-in startup
```

### `M_Picker_EnsureManager`

Canonical manager bootstrapper. It is the one place that ensures the global manager exists and has a valid Application event hook.

It **preserves** the caller's `Application.EnableEvents` state rather than
enforcing one, and reports what it found:

```vb
Public Sub M_Picker_EnsureManager( _
    Optional ByRef EventsDisabledByCaller As Boolean)
```

A hooked manager cannot receive Excel callbacks while events are disabled, but
restoring them is the caller's decision. `DP_RepairRuntime` is the only routine
that deliberately re-enables events.

### `DP_RepairRuntime`

Repairs runtime state after interrupted macros, disabled events, stale manager state, or stale grid icons.

Use when:

- the in-grid icon stopped moving
- right-click entry does not appear after import
- Excel events were disabled by another macro
- the VBA project was reset
- demo workbook state became stale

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
  <img alt="Category" src="https://img.shields.io/badge/category-open_close-217346">
  <img alt="Form" src="https://img.shields.io/badge/form-modeless-blue">
</p>

### `DP_Show`

Shows `UF_DatePicker` modelessly using `ActiveCell` as the initial context. If the active cell contains a valid date, the picker opens on that date. Otherwise it opens on today.

### `DP_Click`

Public callback entry point for UI integrations such as:

- context menu item
- worksheet shape
- in-grid icon
- keyboard shortcut macro assignment

It delegates to the normal ActiveCell-based open path.

### `DP_OpenForActiveCell`

Thin public helper intended for explicit ActiveCell-based open actions.

### `DP_Close`

Closes the DatePicker form and performs related form/timer cleanup.

### `DP_Hide`

Hides the DatePicker form instead of unloading it, keeping it loaded and **available for fast reuse**. Use it where you previously relied on a full close but want the next open to be instant.

`DP_Hide` complements `DP_Preload`: preload warms the form, `DP_Hide` keeps it warm. Use `DP_Close` when you do want the form torn down and timers cleaned up.

---

## 📅 Write-back actions

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/category-write_back-217346">
  <img alt="Date" src="https://img.shields.io/badge/date-today-blue">
  <img alt="DateTime" src="https://img.shields.io/badge/datetime-now-orange">
</p>

### `DP_Today`

Writes today's date without time.

### `DP_Now`

Writes today's date with current system time.

### `M_Picker_SelectDate`

Internal/public bridge used by the form when the user selects a date. It validates date policy and delegates write-back.

### `M_WriteBack_Apply`

Applies the selected value to the target range. This is the lower-level write-back routine used by picker selection logic.

---

## ⚙️ Settings setters

<p align="left">
  <img alt="Category" src="https://img.shields.io/badge/category-settings_setters-6f42c1">
  <img alt="Persistence" src="https://img.shields.io/badge/persistence-registry_backed-217346">
</p>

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
  <img alt="Category" src="https://img.shields.io/badge/category-settings_getters-6f42c1">
  <img alt="Diagnostics" src="https://img.shields.io/badge/diagnostics-useful-blue">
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
  <img alt="Category" src="https://img.shields.io/badge/category-cleanup-orange">
  <img alt="Artifacts" src="https://img.shields.io/badge/artifacts-context_menu_shortcut_icon_timer-blue">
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

Policy:

```text
High-frequency selection refresh  → M_GridIcon_ShowOrMove or M_GridIcon_Hide
Feature disabled                 → M_GridIcon_Remove
Save / print / close / teardown  → M_GridIcon_PurgeAll
```

---

## 🧯 Recommended macro toolbar

<p align="left">
  <img alt="Recommendation" src="https://img.shields.io/badge/recommendation-developer_macros-brightgreen">
  <img alt="Demo" src="https://img.shields.io/badge/demo-useful-blue">
</p>

For demo or development workbooks, expose these macros on a small admin sheet:

```vb
DP_Start
DP_Show
DP_RepairRuntime
DP_Close
M_GridIcon_PurgeAll
M_ContextMenu_Remove
M_KeyboardShortcut_Remove
```

This makes it easy to recover from interrupted tests and validate lifecycle behavior.


---

## 🎛️ Ribbon callbacks

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/category-Ribbon_callbacks-217346">
  <img alt="Location" src="https://img.shields.io/badge/location-standard_module-blue">
</p>

RibbonX `onAction` callbacks must be public procedures in a standard VBA module.

| Procedure | Purpose |
|---|---|
| `Ribbon_ShowPicker` | Opens or refreshes the Date / Time Picker by delegating to `DP_Show` |
| `Ribbon_Reset` | Repairs runtime state by delegating to `DP_RepairRuntime` and can show a success message |
| `Ribbon_Demo` | Toggles the `DATE PICKER DEMO` worksheet: visible sheets are hidden, hidden sheets are shown and activated |

Callbacks should remain thin and should not duplicate DatePicker business logic.

---

## 📘 Demo sheet helpers

<p align="left">
  <img alt="Demo" src="https://img.shields.io/badge/category-demo_sheet-217346">
  <img alt="Visibility" src="https://img.shields.io/badge/visibility-xlSheetVeryHidden-orange">
</p>

| Procedure | Purpose |
|---|---|
| `DP_DemoSheet_Show` | Shows and activates the demo sheet |
| `DP_DemoSheet_HideVeryHidden` | Hides the demo sheet using `xlSheetVeryHidden` |
| `DP_DemoSheet_GetSafeVisibleSheet` | Returns a safe non-demo visible worksheet before hiding the demo sheet |

Recommended lifecycle:

```text
Workbook_Open        → DP_DemoSheet_HideVeryHidden
Ribbon_Demo          → toggle visible / very hidden
Workbook_BeforeClose → DP_DemoSheet_HideVeryHidden
Workbook_BeforeSave  → do not hide demo sheet when AutoSave is used
```

---

## 🪟 Borderless drag helper

<p align="left">
  <img alt="Drag" src="https://img.shields.io/badge/category-borderless_drag-217346">
  <img alt="WinAPI" src="https://img.shields.io/badge/WinAPI-ReleaseCapture_SendMessage-blue">
</p>

| Procedure | Purpose |
|---|---|
| `M_Window_BeginUserFormDrag` | Starts native Windows drag movement for a borderless UserForm |
| `UF_Form_BeginDrag` | Public form method called by the label hook to delegate drag to the module helper |

The helper is best-effort and should silently exit when WinAPI capability is unavailable.
