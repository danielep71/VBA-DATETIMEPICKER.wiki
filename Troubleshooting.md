# 🛟 Troubleshooting

<p align="left">
  <img alt="Troubleshooting" src="https://img.shields.io/badge/Troubleshooting-Runtime_issues-orange">
  <img alt="Repair" src="https://img.shields.io/badge/Repair-DP_RepairRuntime-217346">
  <img alt="Artifacts" src="https://img.shields.io/badge/Artifacts-events_icons_forms-blue">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted recovery clarification — 2026-10-29:** checked against
> [`e4a3303`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/e4a3303479e4fbb8040bb680926df4620b311bd1).
> Use `DP_RepairRuntime` from the copy that owns the runtime, and `DP_Stop` for
> shutdown. The low-level menu/icon/shortcut helper examples below describe
> focused diagnostics in an already-owned session; they are not a substitute
> for ownership-aware repair or shutdown and must not be used to remove a live
> provider's shared state. A lost ownership token requires the stranded-lease
> procedure below. The earlier page baseline is retained; no runtime test is
> claimed by this prose correction.

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

This page lists common runtime symptoms and practical fixes.

---

## 📦 Add-in does not load or picker is missing after install

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Add--in_not_loading-red">
  <img alt="Cause" src="https://img.shields.io/badge/Cause-File_blocked_or_disabled-orange">
</p>

After installing the published `.xlam` — the filename carries the version as
`DATETIMEPICKER.vX.Y.Z.xlam`, `DATETIMEPICKER.v1.2.2.xlam` for the current
release — the Ribbon button, right-click entry, or `Ctrl + Shift + D` may be
missing.

Likely causes:

- The downloaded file is still **blocked** (mark-of-the-web), so its macros never run
- The add-in is not ticked in the Excel Add-ins manager
- The add-in was disabled after a prior crash

Fix:

```text
Right-click the .xlam → Properties → tick Unblock → OK
File → Options → Add-ins → Manage: Excel Add-ins → Go… → confirm it is ticked
File → Options → Add-ins → Manage: Disabled Items → Go… → re-enable if listed
```

Then reopen Excel so the add-in startup runs `DP_Start`.

---

## 🔐 Nothing works, or every entry point refuses

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Every_path_refused-red">
  <img alt="Cause" src="https://img.shields.io/badge/Cause-Stranded_provider_lease-orange">
</p>

A startup or repair refusal means this copy cannot establish the required
ownership. It does not by itself prove a stranded lease: another live copy may
legitimately own the session. Check for that copy first. In the unreleased
v1.2.3 source, a non-owner `DP_Stop` is deliberately quiet (#115), so a refusal
message from every entry point is not a required diagnostic symptom.

The lease lives for the Excel **process**, while the token proving ownership
lives in VBA **module state**. Anything that clears module state without
releasing the lease leaves it owned by nobody:

```text
re-importing a module
resetting the VBA project
an unhandled error that reset the project
```

Loss of the ownership token after re-import is one possible explanation for
"it stopped working after I imported the code". Establish that no live provider
owns the lease before treating it as stranded.

Fix, in order of preference:

```text
1. Save work and restart Excel         clears the process-local lease
2. DP_ForceReleaseProviderLease        only when no other copy is running
   then DP_Start
```

Force-releasing a lease a live copy still owns lets a second copy acquire one,
which is the configuration the lease exists to prevent. See
[[Public API|Public-API]].

> [!NOTE]
> `DP_RepairRuntime` cannot fix this. It verifies ownership before doing
> anything and refuses when the caller cannot prove it — so in this situation it
> is part of the symptom, not the remedy.

---

## 🧱 The project will not compile after import

<p align="left">
  <img alt="Symptom" src="https://img.shields.io/badge/Symptom-Compile_error-red">
  <img alt="Cause" src="https://img.shields.io/badge/Cause-Missing_demo_modules-orange">
</p>

An unresolved `DP_Demo_EnsureDemoSheet` at **Debug → Compile VBAProject** means
the `demo/` modules were not imported. `M_DatePicker` exposes the Ribbon demo
command, which reaches into `demo/M_DP_DEMO.bas`, which calls
`demo/M_DEMO_BUILDER.bas`:

```text
M_DatePicker.bas  ->  M_DP_DEMO.bas  ->  M_DEMO_BUILDER.bas
M_cDP_Test.bas    ->  M_DEMO_BUILDER.bas
```

Both demo modules are required for a compilable project, and the regression pack
needs `M_DEMO_BUILDER.bas` in its own right. See
[[Installation and Import|Installation-and-Import]] and
[#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86).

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

The shortcut is on by default, so `False` means it was turned off. The settings
panel has no checkbox for it; turn it back on with:

```vb
M_Settings_SetEnableKeyboardShortcut True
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

> [!NOTE]
> `DP_RepairRuntime` does not repair settings. It rebuilds the runtime and
> touches persisted values only insofar as `M_Settings_EnsureLoaded` loads them
> if nothing has yet. There is no routine that resets settings to defaults —
> defaults apply only where a stored value is missing or unparseable.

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
- Workbook/add-in does not include the expected RibbonX `customUI/customUI.xml`, its `_rels` part or its images, or the package's root relationship (`_rels/.rels`) does not point at `customUI/customUI.xml` with the Office 2007 extensibility type
- Office object library / `IRibbonControl` signature mismatch

Fix:

```text
Confirm customUI.xml onAction="Ribbon_ShowPicker"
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

There is no command to run here — drag is initiated by a `MouseDown` on a
drag-enabled label, not by a macro. `M_Window_BeginUserFormDrag` takes the form
object and is called from inside the form by `UF_Form_BeginDrag`.

Check instead:

- `M_Platform_CanUseWinAPI` returns `True`
- the form caption is not blank and not shared with another open UserForm —
  the handle is resolved by `FindWindow("ThunderDFrame", <caption>)`, so the
  caption is the lookup key
- `UF_Form_BeginDrag` is `Public`
- only the passive header banner was initialized with `DragEnabled:=True`
- the drag-enabled hook is stored in a live form-level collection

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


