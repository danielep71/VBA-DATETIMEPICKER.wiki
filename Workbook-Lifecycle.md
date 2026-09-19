# 🔁 Workbook Lifecycle

<p align="left">
  <img alt="Lifecycle" src="https://img.shields.io/badge/Lifecycle-Open_save_print_close-217346">
  <img alt="Manager" src="https://img.shields.io/badge/Manager-Application_events-6f42c1">
  <img alt="Cleanup" src="https://img.shields.io/badge/Cleanup-Hard_boundaries-orange">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

The workbook lifecycle should be thin. Let the manager own high-frequency Excel interaction, and let workbook events start or stop the component safely.

---

## 🧭 Lifecycle policy

<p align="left">
  <img alt="Policy" src="https://img.shields.io/badge/Policy-Thin_events-217346">
  <img alt="Avoid" src="https://img.shields.io/badge/Avoid-Duplicate_selection_logic-red">
  <img alt="Safety" src="https://img.shields.io/badge/Safety-Best_effort_cleanup-blue">
</p>

Use this rule:

```text
Workbook_Open          → hide demo sheet very hidden + start DatePicker runtime
Workbook_BeforeSave    → avoid demo-sheet hiding; keep cleanup AutoSave-safe
Workbook_BeforePrint   → optional transient visual cleanup
Workbook_BeforeClose   → hide demo sheet very hidden + DP_Stop
```

Do **not** add workbook-level `SelectionChange` logic for the DatePicker. The manager already hooks Excel Application events through `cDatePickerManager`.

---

## 🚀 Workbook_Open

<p align="left">
  <img alt="Event" src="https://img.shields.io/badge/Event-Workbook_Open-217346">
  <img alt="Action" src="https://img.shields.io/badge/Action-DP_Start-blue">
</p>

`DP_Start` claims the one-provider lease before registering anything
application-wide. If another DatePicker copy already owns the Excel session, it
explains and exits without touching the shortcut, the menu or the icons — so a
workbook that opens second simply has no picker, rather than displacing the one
that is already running.

If this deployment needs its own persisted settings, call
`M_Settings_SetNamespace` **before** `DP_Start`, which loads them.

Recommended:

```vb
Private Sub Workbook_Open()

'
'------------------------------------------------------------------------------
'                           WORKBOOK OPEN
'------------------------------------------------------------------------------
' PURPOSE
'   Starts the DatePicker runtime and hides the demo worksheet when the workbook opens
'
' WHY THIS EXISTS
'   The DatePicker manager, right-click menu, keyboard shortcut, and in-grid icon
'   state are session-level runtime features. The demo worksheet should normally
'   remain very hidden until explicitly toggled through the Ribbon
'
' UPDATED
'   2026-05-10
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' HIDE DEMO SHEET
'------------------------------------------------------------------------------
    'Hide the demo worksheet during normal workbook startup
        DP_DemoSheet_HideVeryHidden

'------------------------------------------------------------------------------
' START DATEPICKER
'------------------------------------------------------------------------------
    'Start the DatePicker runtime integrations
        DP_Start

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Write startup diagnostics without blocking workbook open
        Debug.Print "ThisWorkbook.Workbook_Open" & _
            " | Error=" & VBA.CStr(Err.Number) & _
            " | " & Err.Description

    'Clear the handled startup error
        Err.Clear

End Sub
```

---

## 💾 Workbook_BeforeSave

<p align="left">
  <img alt="Event" src="https://img.shields.io/badge/Event-Workbook_BeforeSave-217346">
  <img alt="AutoSave" src="https://img.shields.io/badge/AutoSave-Do_not_disrupt-orange">
  <img alt="Policy" src="https://img.shields.io/badge/Policy-Lightweight_cleanup-blue">
</p>

Do **not** hide the demo sheet in `Workbook_BeforeSave` when AutoSave is enabled. AutoSave can fire while the user is actively reviewing the demo sheet, and hiding the sheet during save creates a poor user experience.

Recommended policy:

```text
Demo sheet visibility       → do not change on save
Modeless form cleanup       → optional
Grid icon purge             → optional, depending on workbook policy
Hard cleanup                → prefer BeforeClose / manual repair
```

If you keep a save event, make it lightweight and AutoSave-safe:

```vb
Private Sub Workbook_BeforeSave( _
    ByVal SaveAsUI As Boolean, _
    Cancel As Boolean)

    'Suppress save-cleanup errors
        On Error Resume Next

    'Exit if another process has already cancelled the save
        If Cancel Then Exit Sub

    'Optional: purge grid icons only if your workbook policy requires it
        'M_GridIcon_PurgeAll

    'Do not hide the demo sheet here
        'DP_DemoSheet_HideVeryHidden

    'Clear any suppressed cleanup error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub
```

For demo workbooks, it is usually better to hide the demo sheet on open and close, not on save.

---

## 🖨️ Workbook_BeforePrint

<p align="left">
  <img alt="Event" src="https://img.shields.io/badge/Event-Workbook_BeforePrint-217346">
  <img alt="Output" src="https://img.shields.io/badge/Output-Clean_print-blue">
  <img alt="Artifacts" src="https://img.shields.io/badge/Artifacts-Hidden_or_purged-orange">
</p>

```vb
Private Sub Workbook_BeforePrint(Cancel As Boolean)

    'Suppress print-cleanup errors
        On Error Resume Next

    'Exit if another process has already canceled the print
        If Cancel Then Exit Sub

    'Close any visible DatePicker form
        DP_Close

    'Purge in-grid icon shapes before print
        M_GridIcon_PurgeAll

    'Clear any suppressed cleanup error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub
```

---

## 🔒 Workbook_BeforeClose

<p align="left">
  <img alt="Event" src="https://img.shields.io/badge/Event-Workbook_BeforeClose-217346">
  <img alt="Cleanup" src="https://img.shields.io/badge/Cleanup-Session_shutdown-orange">
  <img alt="Safety" src="https://img.shields.io/badge/Safety-No_cancel_changes-blue">
</p>

Call `DP_Stop`. It is the supported shutdown API, not something you implement
yourself.

Shutdown is a transaction. Every cleanup step is attempted even after an earlier
one fails, each outcome is recorded, and the provider lease is released **last**,
only once critical cleanup is proven clean. A lease-bar deletion that cannot be
verified retains the local ownership token rather than discarding it, so a failed
shutdown does not surrender the proof a later retry needs.

That is why a hand-rolled teardown is worse than it looks: it does not just skip
ownership verification; it also decides that cleanup succeeded without checking.

```vb
Private Sub Workbook_BeforeClose(Cancel As Boolean)

    'Suppress shutdown errors
        On Error Resume Next

    'Exit if another process has already cancelled workbook close
        If Cancel Then Exit Sub

    'Return the demo worksheet to very hidden state
        DP_DemoSheet_HideVeryHidden

    'Stop the DatePicker runtime and release the provider lease
        DP_Stop

    'Clear any suppressed teardown error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub
```

This event should not set `Cancel`. It should only clean up.

> [!WARNING]
> **Do not hand-roll this sequence from the low-level helpers.**
>
> Through `v1.2.0` this page recommended an explicit teardown that set
> `gDP_Manager = Nothing` and then called `M_ContextMenu_Remove`,
> `M_KeyboardShortcut_Remove`, `M_Timer_Stop`, `DP_Close` and
> `M_GridIcon_PurgeAll` directly. That recipe was unsafe in two ways, and it is
> corrected here rather than in place, so the record of what was published stands.
>
> It never released the provider lease. An owner that ran it removed its own
> registrations while leaving the lease held, stranding ownership for the rest of
> the Excel process.
>
> Worse, it bypassed ownership verification entirely. `DP_Stop` and
> `DP_RepairRuntime` refuse a caller that cannot prove it owns the lease; the
> low-level helpers do not check, because they are the internals those APIs call
> once admission has already been proven. A **refused** second copy that ran the
> recipe therefore removed the true owner's shortcut, menu entry and icons —
> exactly the damage the one-provider lease exists to prevent.

### Low-level cleanup helpers

`M_ContextMenu_Remove`, `M_KeyboardShortcut_Remove`, `M_Timer_Stop` and
`M_GridIcon_PurgeAll` are internal and diagnostic. They are `Public` because
Excel, `Application.Run` and the regression harness must resolve them, which is
not the same as being a supported API.

They perform no ownership check and are **not substitutes for the
ownership-aware lifecycle API**:

```text
shut the component down    → DP_Stop
recover a broken runtime   → DP_RepairRuntime
close a visible form       → DP_Close
```

Reach for a low-level helper only when you are diagnosing a specific problem by
hand and you already know your copy owns the session.

---

## ⚠️ Close-cancel caveat

<p align="left">
  <img alt="Caveat" src="https://img.shields.io/badge/Caveat-Excel_close_prompt-orange">
  <img alt="Behavior" src="https://img.shields.io/badge/Behavior-Known-lightgrey">
</p>

Excel can fire `BeforeClose`, then later let the user cancel the close from a save prompt. If that happens, cleanup may already have run while the workbook remains open.

In that case, run:

```vb
DP_Start
```

> [!IMPORTANT]
> Use `DP_Start`, not `DP_RepairRuntime`. A completed `BeforeClose` has already
> run `DP_Stop`, which released the provider lease, so this project no longer
> owns the session. `DP_RepairRuntime` verifies ownership before doing anything
> and exits with a refusal when the caller cannot prove it — it repairs a runtime
> you still own, it does not reclaim one you released.
>
> `DP_Start` is the correct call because it re-acquires the lease and re-registers
> from scratch.
>
> `DP_RepairRuntime` remains the right choice for a runtime that is still owned
> but misbehaving — stale icons, events switched off by another macro — which is
> the situation described under
> [Troubleshooting](Troubleshooting).

---

## ✅ Lifecycle checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/Checklist-Lifecycle-brightgreen">
  <img alt="Events" src="https://img.shields.io/badge/Events-Minimal-blue">
</p>

- ✅ `Workbook_Open` hides the demo sheet and calls `DP_Start`
- ✅ `BeforeSave` does not hide the demo sheet when AutoSave is used
- ✅ `BeforePrint` closes form and purges grid icons
- ✅ `BeforeClose` hides the demo sheet and calls `DP_Stop`
- ✅ no lifecycle recipe bypasses ownership verification or strands the lease
- ✅ no workbook-level selection-change logic duplicates the manager
- ✅ `DP_RepairRuntime` is available as a manual recovery macro
