# 🛟 Troubleshooting

<p align="left">
  <img alt="Troubleshooting" src="https://img.shields.io/badge/troubleshooting-runtime_issues-orange">
  <img alt="Repair" src="https://img.shields.io/badge/repair-DP_RepairRuntime-217346">
  <img alt="Artifacts" src="https://img.shields.io/badge/artifacts-events_icons_forms-blue">
</p>

This page lists common runtime symptoms and practical fixes.

---

## 🖱️ In-grid icon does not move

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/symptom-icon_not_moving-red">
  <img alt="Likely_Cause" src="https://img.shields.io/badge/cause-events_disabled-orange">
</p>

Likely causes:

- `Application.EnableEvents = False`
- manager was released or not recreated
- stale worksheet shape reference
- selected cell is not eligible

Fix:

```vb
DP_RepairRuntime
```

If needed:

```vb
Application.EnableEvents = True
M_GridIcon_PurgeAll
DP_Start
```

---

## 📌 Duplicate or stale grid icons remain

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/symptom-stale_icons-red">
  <img alt="Fix" src="https://img.shields.io/badge/fix-purge_all-217346">
</p>

Run:

```vb
M_GridIcon_PurgeAll
```

Then restart:

```vb
DP_Start
```

Also verify workbook `BeforeSave`, `BeforePrint`, and `BeforeClose` events call grid-icon purge logic.

---

## 🧭 Right-click menu entry missing

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/symptom-context_menu_missing-orange">
  <img alt="Feature" src="https://img.shields.io/badge/feature-right_click-blue">
</p>

Check setting:

```vb
Debug.Print M_Settings_GetShowRightClick()
```

Refresh menu:

```vb
M_ContextMenu_Update
```

Remove and rebuild:

```vb
M_ContextMenu_Remove
M_ContextMenu_Update
```

---

## ⌨️ Keyboard shortcut does not work

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/symptom-shortcut_missing-orange">
  <img alt="Shortcut" src="https://img.shields.io/badge/shortcut-Ctrl_%2B_Shift_%2B_D-blue">
</p>

Check setting:

```vb
Debug.Print M_Settings_GetEnableKeyboardShortcut()
```

Refresh shortcut:

```vb
M_KeyboardShortcut_Update
```

If another macro or add-in took the same shortcut, choose a different assignment in code or remove the conflict.

---

## 🪟 Form opens in strange position

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/symptom-positioning-orange">
  <img alt="WinAPI" src="https://img.shields.io/badge/WinAPI-capability_dependent-blue">
</p>

Mouse positioning requires platform capability. Recommended policy:

```text
M_Window_MoveFormToMouse → M_Platform_CanUseWinAPI
M_Window_RemoveTitleBar  → M_Platform_ShouldUseWinAPI
```

If WinAPI is unavailable, the form should still open normally, but may not position near the mouse.

---

## ⚙️ Settings do not persist

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/symptom-settings_not_saved-red">
  <img alt="Storage" src="https://img.shields.io/badge/storage-registry-blue">
</p>

Check:

- settings Save action is clicked
- registry access is not blocked by policy
- code uses stable `VBA_DATETIMEPICKER` app name
- setter routines call save where expected

Force reload:

```vb
M_Settings_Load
```

Repair runtime:

```vb
DP_RepairRuntime
```

---

## 🧷 Runtime label clicks do not fire

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/symptom-label_events_stopped-red">
  <img alt="Cause" src="https://img.shields.io/badge/cause-hook_collection_released-orange">
</p>

Runtime label hooks must be stored in form-level collections. If a hook is created in a local variable and not stored, it is destroyed and events stop firing.

Check that the form keeps collections such as:

```vb
mDayLabelHooks
mHeaderLabelHooks
mPickerPanelHooks
mFooterLabelHooks
mSettingsPanelHooks
```

---

## 🧯 General recovery macro

<p align="left">
  <img alt="Recovery" src="https://img.shields.io/badge/recovery-safe_default-217346">
  <img alt="Macro" src="https://img.shields.io/badge/macro-copy_ready-blue">
</p>

```vb
Public Sub DP_Admin_FullRepair()

    On Error Resume Next

    Application.EnableEvents = True
    DP_Close
    M_Timer_Stop
    M_ContextMenu_Remove
    M_KeyboardShortcut_Remove
    M_GridIcon_PurgeAll
    Set gDP_Manager = Nothing

    Err.Clear
    On Error GoTo 0

    DP_Start

End Sub
```

Use this in a demo workbook or during development.
