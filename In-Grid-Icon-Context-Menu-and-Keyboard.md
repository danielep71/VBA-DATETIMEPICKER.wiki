# 🖱️ In-Grid Icon, Context Menu and Keyboard

<p align="left">
  <img alt="Entry_Points" src="https://img.shields.io/badge/entry_points-grid_icon_context_menu_keyboard-217346">
  <img alt="UX" src="https://img.shields.io/badge/UX-worksheet_friendly-blue">
  <img alt="Cleanup" src="https://img.shields.io/badge/cleanup-important-orange">
</p>

The Date / Time Picker provides multiple entry points so users can open it naturally from worksheet workflows.

---

## 📌 In-grid icon

<p align="left">
  <img alt="Feature" src="https://img.shields.io/badge/feature-in_grid_icon-217346">
  <img alt="Object" src="https://img.shields.io/badge/object-worksheet_shape-blue">
  <img alt="Performance" src="https://img.shields.io/badge/performance-hide_move_reuse-brightgreen">
</p>

The in-grid icon is a worksheet shape shown near eligible cells. It is intended to feel contextual without polluting workbook content.

Policy:

```text
Eligible selection       → show or move icon
Non-eligible selection   → hide icon
Feature disabled         → remove tracked icon
Save/print/close         → purge all DatePicker icons
```

Important routines:

```vb
M_GridIcon_ShowOrMove
M_GridIcon_Hide
M_GridIcon_PreCreateHidden
M_GridIcon_Remove
M_GridIcon_PurgeAll
```

---

## 🧠 Why hide instead of delete on selection changes

<p align="left">
  <img alt="Policy" src="https://img.shields.io/badge/policy-selection_refresh-217346">
  <img alt="Reason" src="https://img.shields.io/badge/reason-reduce_flicker-blue">
</p>

Selection changes can fire constantly. Recreating shapes repeatedly is expensive and visually noisy.

Therefore:

```text
High-frequency non-eligible selection → M_GridIcon_Hide
```

But when the user disables the feature:

```text
Feature disabled → M_GridIcon_Remove
```

And at hard workbook boundaries:

```text
BeforeSave / BeforePrint / BeforeClose → M_GridIcon_PurgeAll
```

---

## 🧷 Context menu

<p align="left">
  <img alt="Feature" src="https://img.shields.io/badge/feature-right_click_menu-217346">
  <img alt="Tag" src="https://img.shields.io/badge/tag-VBA_DATETIMEPICKER-blue">
</p>

The context-menu entry uses a stable legacy tag:

```vb
DP_CONTEXT_MENU_TAG = "VBA_DATETIMEPICKER"
```

Keep this stable for cleanup and compatibility.

The user-facing caption should be:

```text
Date / Time Picker
```

Important routines:

```vb
M_ContextMenu_Update
M_ContextMenu_Remove
```

Use `M_ContextMenu_Remove` during workbook close or when repairing UI state.

---

## ⌨️ Keyboard shortcut

<p align="left">
  <img alt="Feature" src="https://img.shields.io/badge/feature-keyboard_shortcut-217346">
  <img alt="Shortcut" src="https://img.shields.io/badge/shortcut-Ctrl_%2B_Shift_%2B_D-orange">
</p>

Default shortcut:

```text
Ctrl + Shift + D
```

Important routines:

```vb
M_KeyboardShortcut_Update
M_KeyboardShortcut_Remove
```

The keyboard shortcut is a useful fallback when the user disables both visual/contextual entry points.

---

## 🧯 Cleanup recipes

<p align="left">
  <img alt="Recipes" src="https://img.shields.io/badge/recipes-cleanup-orange">
  <img alt="Safety" src="https://img.shields.io/badge/safety-best_effort-blue">
</p>

Remove all integration entry points:

```vb
M_ContextMenu_Remove
M_KeyboardShortcut_Remove
M_GridIcon_PurgeAll
```

Repair after a broken test:

```vb
DP_RepairRuntime
```

Before saving or printing:

```vb
DP_Close
M_GridIcon_PurgeAll
```

Before workbook close:

```vb
Set gDP_Manager = Nothing
M_ContextMenu_Remove
M_KeyboardShortcut_Remove
M_Timer_Stop
DP_Close
M_GridIcon_PurgeAll
```

---

## ✅ Integration checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-entry_points-brightgreen">
  <img alt="Artifacts" src="https://img.shields.io/badge/artifacts-controlled-blue">
</p>

- ✅ right-click menu caption uses `Date / Time Picker`
- ✅ command-bar tag remains `VBA_DATETIMEPICKER`
- ✅ keyboard shortcut is removed on close
- ✅ grid icon is hidden during normal selection churn
- ✅ grid icon is removed when disabled
- ✅ grid icons are purged before save/print/close
- ✅ repair macro restores entry points after interrupted macros
