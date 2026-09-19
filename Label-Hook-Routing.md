# 🧷 Label Hook Routing

<p align="left">
  <img alt="Class" src="https://img.shields.io/badge/class-cDatePickerLabelHook-6f42c1">
  <img alt="Pattern" src="https://img.shields.io/badge/pattern-WithEvents_router-217346">
  <img alt="Scope" src="https://img.shields.io/badge/scope-runtime_labels-blue">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

Runtime-created MSForms labels do not expose normal UserForm event procedures. `cDatePickerLabelHook` provides the small `WithEvents` layer required to capture their `Click`, `MouseMove`, and optional `MouseDown` events.

---

## 🎯 Purpose

<p align="left">
  <img alt="Purpose" src="https://img.shields.io/badge/purpose-event_routing-217346">
  <img alt="Logic" src="https://img.shields.io/badge/logic-no_business_logic-blue">
</p>

The hook class should do only three things:

1. route click actions to the form
2. route hover events to the form
3. optionally route MouseDown from selected drag surfaces to the form

It should not contain date selection logic, form layout logic, settings persistence, workbook integration behavior, or WinAPI implementation details.

---

## 🖱️ Click routing

<p align="left">
  <img alt="Click" src="https://img.shields.io/badge/click-action_name-217346">
  <img alt="Handler" src="https://img.shields.io/badge/handler-configurable-blue">
</p>

A typical hook initialization looks like:

```vb
LabelHook.Initialize Me, Lbl_HeaderMonth, "SHOW_MONTH_PANEL", "HEADER"
```

Meaning:

```text
OwnerForm       → Me
TargetLabel     → Lbl_HeaderMonth
ActionName      → SHOW_MONTH_PANEL
HoverMode       → HEADER
Click handler   → default UF_PickerPanel_HandleAction
```

When the label is clicked, the hook calls the configured owner-form handler with the action name.

---

## 🎨 Hover routing

<p align="left">
  <img alt="Hover" src="https://img.shields.io/badge/hover-mode_based-217346">
  <img alt="Modes" src="https://img.shields.io/badge/modes-DAY_HEADER_PICKER_FOOTER_SETTINGS-orange">
</p>

Supported hover modes:

```text
NONE
DAY
HEADER
PICKER
FOOTER
SETTINGS
```

Routing target examples:

```text
DAY       → UF_DayCell_HoverApply
HEADER    → UF_Header_HoverApply
PICKER    → UF_PickerPanel_HoverApply
FOOTER    → UF_Footer_HoverApply
SETTINGS  → UF_SettingsPanel_HoverApply
```

Hover routing is best-effort and suppresses errors because MouseMove is high-frequency.

---
---

## 🪟 Optional MouseDown drag routing

<p align="left">
  <img alt="Drag" src="https://img.shields.io/badge/drag-optional_MouseDown-217346">
  <img alt="Surface" src="https://img.shields.io/badge/surface-passive_header-blue">
  <img alt="Safety" src="https://img.shields.io/badge/safety-best_effort-orange">
</p>

Borderless UserForms lose the native title-bar drag area. The hook class can optionally route `MouseDown` from a runtime-created label to a public form method such as:

```vb
UF_Form_BeginDrag
```

Recommended policy:

```text
Passive header banner      → DragEnabled = True
Month/year captions        → keep normal click behavior
Navigation arrows          → keep normal click behavior
Settings icons             → keep normal click behavior
```

The hook should only start drag behavior when:

```text
mIsInitialized = True
mDragEnabled = True
Button = 1
mOwnerForm is available
```

The actual movement belongs in `M_Window_BeginUserFormDrag`, not in the hook class.



## 🧹 Collection ownership

<p align="left">
  <img alt="Lifecycle" src="https://img.shields.io/badge/lifecycle-collection_owned-217346">
  <img alt="Risk" src="https://img.shields.io/badge/risk-events_stop_if_released-red">
</p>

Hook instances must be stored in module-level form collections:

```vb
Private mDayLabelHooks As Collection
Private mHeaderLabelHooks As Collection
Private mPickerPanelHooks As Collection
Private mFooterLabelHooks As Collection
Private mSettingsPanelHooks As Collection
```

If the hook objects are not stored, they are destroyed and events stop firing.

---

## 🚫 Removed dead-code lifecycle

<p align="left">
  <img alt="Dead_Code" src="https://img.shields.io/badge/dead_code-NotifyMouseLeft_removed-orange">
  <img alt="Hover_Reset" src="https://img.shields.io/badge/hover_reset-form_owned-217346">
</p>

Do not use a per-hook simulated MouseLeave lifecycle for this version. The form already owns hover reset through central trackers and `UserForm_MouseMove`.

Remove these if present:

```text
NotifyMouseLeft
LeaveHandlerName
mLeaveHandlerName
mIsHovered
DP_ERR_LEAVE_*
```

This keeps the hook class focused and avoids a parallel hover lifecycle.

---

## ✅ Hook checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-hook_class-brightgreen">
  <img alt="Simplicity" src="https://img.shields.io/badge/simplicity-high-blue">
</p>

- ✅ hook stores target `MSForms.Label`
- ✅ hook stores owner form as `Object`
- ✅ hook normalizes action and hover mode
- ✅ hook validates owner/label references
- ✅ hook avoids initialization-time `CallByName` probes
- ✅ hook suppresses hover-routing errors
- ✅ hook routes optional MouseDown drag only for explicitly drag-enabled labels
- ✅ hook preserves click-routing diagnostic context
- ✅ hook has no date/business logic
