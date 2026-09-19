# 🛟 Troubleshooting

<p align="left">
  <img alt="Troubleshooting" src="https://img.shields.io/badge/Troubleshooting-Runtime_issues-orange">
  <img alt="Repair" src="https://img.shields.io/badge/Repair-DP_RepairRuntime-217346">
  <img alt="Artifacts" src="https://img.shields.io/badge/Artifacts-events_icons_forms-blue">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

This page lists common runtime symptoms and practical fixes.

---

## 📦 Add-in does not load or picker is missing after install

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Add--in_not_loading-red">
  <img alt="Cause" src="https://img.shields.io/badge/Cause-File_blocked_or_disabled-orange">
</p>

After installing `DATETIMEPICKER.xlam`, the Ribbon button, right-click entry, or `Ctrl + Shift + D` may be missing.

Likely causes:

- The downloaded file is still **blocked** (mark-of-the-web), so its macros never run
- The add-in is not ticked in the Excel Add-ins manager
- The add-in was disabled after a prior crash

Fix:

```text
Right-click DATETIMEPICKER.xlam → Properties → tick Unblock → OK
File → Options → Add-ins → Manage: Excel Add-ins → Go… → confirm it is ticked
File → Options → Add-ins → Manage: Disabled Items → Go… → re-enable if listed
```

Then reopen Excel so the add-in startup runs `DP_Start`.

---

## 🖱️ In-grid icon does not move

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Icon_not_moving-red">
  <img alt="Likely_Cause" src="https://img.shields.io/badge/Cause-Events_disabled-orange">
</p>

Likely causes:

- `Application.EnableEvents = False`
- Manager was released or not recreated
- Stale worksheet shape reference
- Selected cell is not eligible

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
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Stale_icons-red">
  <img alt="Fix" src="https://img.shields.io/badge/Fix-Purge_all-217346">
</p>

Run:

```vb
M_GridIcon_PurgeAll
```

Then restart:

```vb
DP_Start
```

Also, verify workbook `BeforeSave`, `BeforePrint`, and `BeforeClose` events call grid-icon purge logic.

---

## 🧭 Right-click menu entry missing

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Context_menu_missing-orange">
  <img alt="Feature" src="https://img.shields.io/badge/Feature-Right_click-blue">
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
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Shortcut_missing-orange">
  <img alt="Shortcut" src="https://img.shields.io/badge/Shortcut-Ctrl_%2B_Shift_%2B_D-blue">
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
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Positioning-orange">
  <img alt="WinAPI" src="https://img.shields.io/badge/WinAPI-Capability_dependent-blue">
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
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Settings_not_saved-red">
  <img alt="Storage" src="https://img.shields.io/badge/Storage-Registry-blue">
</p>

Check:

- Settings Save action is clicked
- Registry access is not blocked by policy
- Code uses stable `VBA_DATETIMEPICKER` app name
- Setter routines call save where expected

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
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Label_events_stopped-red">
  <img alt="Cause" src="https://img.shields.io/badge/Cause-Hook_collection_released-orange">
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
  <img alt="Recovery" src="https://img.shields.io/badge/Recovery-Safe_default-217346">
  <img alt="Macro" src="https://img.shields.io/badge/Macro-Copy_ready-blue">
</p>

```vb
Public Sub DP_Admin_FullRepair()

    DP_RepairRuntime

End Sub
```

`DP_RepairRuntime` is the supported recovery path. It runs the same cleanup
transaction as shutdown — every step attempted even after one fails, each
outcome recorded — then rebuilds the runtime, and only if that cleanup proved
clean. It never releases the provider lease, because repair means the same
provider continues to own the session. It also forces
`Application.EnableEvents` back on deliberately, since a caller that left it off
is the usual reason repair is needed.

> [!WARNING]
> Earlier versions of this page suggested clearing `gDP_Manager` and calling the
> removal helpers by hand under `On Error Resume Next`. Do not do that. It
> bypasses ownership verification, leaves the provider lease held so no project
> can reclaim it, and declares cleanup successful without checking any of it.

Use this in a demo workbook or during development.


---

## 🎛️ Ribbon button does nothing

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Ribbon_no_action-red">
  <img alt="Cause" src="https://img.shields.io/badge/Cause-Callback_name_mismatch-orange">
</p>

Likely causes:

- RibbonX `onAction` name does not exactly match the public VBA procedure
- Callback is not in a standard module
- Workbook/add-in does not include the expected RibbonX `customUI14.xml`
- Office object library / `IRibbonControl` signature mismatch

Fix:

```text
Confirm customUI14.xml onAction="Ribbon_ShowPicker"
Confirm Public Sub Ribbon_ShowPicker(ByVal Control As IRibbonControl)
Compile the VBA project
```

---

## 📘 Demo sheet does not toggle

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Demo_not_toggling-red">
  <img alt="Sheet" src="https://img.shields.io/badge/Sheet-DATE_PICKER_DEMO-blue">
</p>

Likely causes:

- Demo sheet is missing
- Demo sheet name differs from `DATE PICKER DEMO`
- Workbook structure is protected
- No other visible sheet exists when trying to hide the demo sheet

Fix:

```vb
DP_DemoSheet_Show
DP_DemoSheet_HideVeryHidden
```

Confirm that at least one non-demo worksheet remains visible.

---

## 🪟 Borderless form does not move

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Form_not_draggable-red">
  <img alt="WinAPI" src="https://img.shields.io/badge/Cause-WinAPI_or_handle-orange">
</p>

Likely causes:

- WinAPI capability is unavailable
- Form caption is blank or not unique enough for handling resolution
- Drag was assigned to the wrong label
- The drag-enabled label hook was not stored in a live collection

Fix:

```vb
M_Window_BeginUserFormDrag Me
```

Confirm the form exposes:

```vb
UF_Form_BeginDrag
```

and that only the passive header banner is initialized with drag behavior enabled.

---

## ⏳ First open feels slow

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Slow_first_open-orange">
  <img alt="Fix" src="https://img.shields.io/badge/Fix-DP_Preload-217346">
</p>

The very first open loads and builds the modeless form, which can make it feel slightly slow. Warm the form at startup so the first real open is instant:

```vb
Private Sub Workbook_Open()
    DP_Start
    DP_Preload      ' load and hide the form ahead of first use
End Sub
```

Use `DP_Hide` instead of a full close where you want the form to stay warm between uses.


