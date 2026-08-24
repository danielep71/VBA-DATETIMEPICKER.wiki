# 🧪 Testing and Demo Guide

<p align="left">
  <img alt="Testing" src="https://img.shields.io/badge/testing-smoke_regression_demo-217346">
  <img alt="Scope" src="https://img.shields.io/badge/scope-Excel_runtime-blue">
  <img alt="Status" src="https://img.shields.io/badge/status-manual_friendly-orange">
  <img alt="Ribbon" src="https://img.shields.io/badge/Ribbon-tests_required_if_enabled-217346">
</p>

> **Applies to:** `v1.2.0` &nbsp;·&nbsp; **Reviewed commit:** [`6435c91`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/6435c9170f1707a6269f2e307d158a0faf0cae21)

This project benefits from practical manual tests because much of the behavior depends on Excel UI events, modeless UserForms, worksheet shapes, and command bars.

---

## 🚦 Smoke test

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-smoke-217346">
  <img alt="Duration" src="https://img.shields.io/badge/duration-short-brightgreen">
</p>

Run after every import or release build:

1. Open workbook
2. Run `DP_Start`
3. Select a date-formatted cell
4. Confirm in-grid icon appears or moves
5. Click icon or run `DP_Show`
6. Select a date
7. Confirm value is written to ActiveCell
8. Run `DP_Close`
9. Run `M_GridIcon_PurgeAll`
10. Save workbook and confirm no visible disruption if AutoSave is enabledible icon remains

---

## 🧭 Manager/event tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-manager_events-6f42c1">
  <img alt="Events" src="https://img.shields.io/badge/events-selection_save_print_close-blue">
</p>

Validate:

- selection change on eligible cells
- selection change on non-eligible cells
- sheet activation
- workbook activation/deactivation
- workbook before save
- workbook before print
- workbook before close
- Excel events disabled/re-enabled

Manual repair test:

```vb
Application.EnableEvents = False
DP_RepairRuntime
```

Expected result: events are re-enabled, stale icons are purged, manager is recreated, current context refreshes.

---

## 📅 Calendar grid tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-calendar_grid-217346">
  <img alt="Dates" src="https://img.shields.io/badge/dates-edge_cases-orange">
</p>

Test these dates:

```text
Today
Month end
Year end
Leap day
February 28 / 29
Outside-month leading day
Outside-month trailing day
Minimum supported year boundary
Maximum supported year boundary
```

Validate:

- correct day captions
- correct month/year header
- selected date highlight
- today highlight
- outside-month behavior
- weekend formatting
- keyboard movement across month boundaries

---

## ⚙️ Settings tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-settings-6f42c1">
  <img alt="Persistence" src="https://img.shields.io/badge/persistence-registry-blue">
</p>

For each setting:

1. Change value in settings panel
2. Save
3. Confirm immediate side effect where applicable
4. Close picker
5. Reopen picker
6. Confirm persisted value is loaded

Specific checks:

```text
First day: Sunday / Monday
Use local names: True / False
Live clock: Static / Live
Compact layout: Normal / Compact
Highlight weekends: True / False
Allow outside-month selection: True / False
Close after selection: True / False
Right-click menu: True / False
In-grid icon: True / False
Use WinAPI styling: True / False
```

---

## 🖱️ Entry point tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-entry_points-217346">
  <img alt="UI" src="https://img.shields.io/badge/UI-right_click_grid_keyboard-blue">
</p>

Validate all enabled entry points:

- right-click menu item opens picker
- grid icon opens picker
- `Ctrl + Shift + D` opens picker
- `DP_Show` opens picker
- `DP_Click` opens picker

Then disable right-click and in-grid icon. Confirm keyboard fallback remains enabled or is explicitly restored by settings logic.

---

## 🧹 Cleanup tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-cleanup-orange">
  <img alt="Artifacts" src="https://img.shields.io/badge/artifacts-no_stale_shapes-blue">
</p>

Before release, verify:

```vb
DP_Close
M_Timer_Stop
M_ContextMenu_Remove
M_KeyboardShortcut_Remove
M_GridIcon_PurgeAll
Set gDP_Manager = Nothing
```

Expected:

- no DatePicker form remains loaded
- no timer keeps firing
- no context menu duplicate remains
- shortcut is removed or reset
- no `DP_GridIcon` shapes remain in open workbooks
- manager can be restarted by `DP_Start`

---
---

## 🎛️ Ribbon and demo-sheet tests

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/test-Ribbon_callbacks-217346">
  <img alt="Demo" src="https://img.shields.io/badge/test-demo_toggle-blue">
</p>

When RibbonX is included, test:

1. Click **Show Picker** and confirm the picker opens or refreshes.
2. Click **Repair Runtime** and confirm runtime repair completes and the success message appears.
3. Click **Demo** while the demo sheet is hidden and confirm it becomes visible and active.
4. Click **Demo** again while the demo sheet is visible and confirm it becomes `xlSheetVeryHidden`.
5. Reopen the workbook and confirm the demo sheet starts very hidden.
6. Close the workbook and confirm close cleanup does not raise errors.
7. Confirm `Workbook_BeforeSave` does not hide the demo sheet when AutoSave is active.

---

## 🪟 Borderless drag tests

<p align="left">
  <img alt="Drag" src="https://img.shields.io/badge/test-borderless_drag-217346">
  <img alt="Surface" src="https://img.shields.io/badge/surface-header_banner-blue">
</p>

When borderless styling is enabled:

1. Open the picker.
2. Drag the passive header surface.
3. Confirm the form moves.
4. Click month/year captions and confirm they still open picker panels.
5. Click navigation arrows and confirm they still navigate.
6. Disable WinAPI styling and confirm the picker still works even if drag is unavailable.



## ✅ Demo workbook checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-demo_workbook-brightgreen">
  <img alt="Audience" src="https://img.shields.io/badge/audience-GitHub_users-blue">
</p>

A good demo workbook should include:

- sample date cells
- blank but date-formatted cells
- non-date cells
- protected/edge-case sheet if relevant
- buttons for `DP_Start`, `DP_Show`, `DP_RepairRuntime`, `DP_Close`
- explanation of settings
- screenshots matching the README
- clear cleanup button using `M_GridIcon_PurgeAll`
