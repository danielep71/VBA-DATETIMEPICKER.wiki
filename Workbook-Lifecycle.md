# 🔁 Workbook Lifecycle

<p align="left">
  <img alt="Lifecycle" src="https://img.shields.io/badge/lifecycle-open_save_print_close-217346">
  <img alt="Manager" src="https://img.shields.io/badge/manager-Application_events-6f42c1">
  <img alt="Cleanup" src="https://img.shields.io/badge/cleanup-hard_boundaries-orange">
</p>

The workbook lifecycle should be thin. Let the manager own high-frequency Excel interaction, and let workbook events start or stop the component safely.

---

## 🧭 Lifecycle policy

<p align="left">
  <img alt="Policy" src="https://img.shields.io/badge/policy-thin_events-217346">
  <img alt="Avoid" src="https://img.shields.io/badge/avoid-duplicate_selection_logic-red">
  <img alt="Safety" src="https://img.shields.io/badge/safety-best_effort_cleanup-blue">
</p>

Use this rule:

```text
Workbook_Open          → start DatePicker runtime
Workbook_BeforeSave    → remove transient visual artifacts
Workbook_BeforePrint   → remove transient visual artifacts
Workbook_BeforeClose   → remove session integrations and transient artifacts
```

Do **not** add workbook-level `SelectionChange` logic for the DatePicker. The manager already hooks Excel Application events through `cDatePickerManager`.

---

## 🚀 Workbook_Open

<p align="left">
  <img alt="Event" src="https://img.shields.io/badge/event-Workbook_Open-217346">
  <img alt="Action" src="https://img.shields.io/badge/action-DP_Start-blue">
</p>

Recommended:

```vb
Private Sub Workbook_Open()

'
'------------------------------------------------------------------------------
'                           WORKBOOK OPEN
'------------------------------------------------------------------------------
' PURPOSE
'   Starts the DatePicker runtime when the workbook opens
'
' WHY THIS EXISTS
'   The DatePicker manager, right-click menu, keyboard shortcut, and in-grid icon
'   state are session-level runtime features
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
  <img alt="Event" src="https://img.shields.io/badge/event-Workbook_BeforeSave-217346">
  <img alt="Artifacts" src="https://img.shields.io/badge/artifacts-clear_before_save-orange">
  <img alt="Icon" src="https://img.shields.io/badge/icon-purge-blue">
</p>

Runtime grid icons should not become workbook content. Add a best-effort cleanup before save:

```vb
Private Sub Workbook_BeforeSave( _
    ByVal SaveAsUI As Boolean, _
    Cancel As Boolean)

    'Suppress save-cleanup errors
        On Error Resume Next

    'Exit if another process has already cancelled the save
        If Cancel Then Exit Sub

    'Close any visible DatePicker form
        DP_Close

    'Purge in-grid icon shapes before save
        M_GridIcon_PurgeAll

    'Clear any suppressed cleanup error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub
```

The manager also contains Application-level save handling. The workbook event is a useful local fallback for demo workbooks and distributed `.xlsm` files.

---

## 🖨️ Workbook_BeforePrint

<p align="left">
  <img alt="Event" src="https://img.shields.io/badge/event-Workbook_BeforePrint-217346">
  <img alt="Output" src="https://img.shields.io/badge/output-clean_print-blue">
  <img alt="Artifacts" src="https://img.shields.io/badge/artifacts-hidden_or_purged-orange">
</p>

```vb
Private Sub Workbook_BeforePrint(Cancel As Boolean)

    'Suppress print-cleanup errors
        On Error Resume Next

    'Exit if another process has already cancelled the print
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
  <img alt="Event" src="https://img.shields.io/badge/event-Workbook_BeforeClose-217346">
  <img alt="Cleanup" src="https://img.shields.io/badge/cleanup-session_shutdown-orange">
  <img alt="Safety" src="https://img.shields.io/badge/safety-no_cancel_changes-blue">
</p>

If you have implemented a project-level `DP_Stop` wrapper, call that here. If not, use the explicit cleanup sequence below.

```vb
Private Sub Workbook_BeforeClose(Cancel As Boolean)

    'Suppress shutdown errors
        On Error Resume Next

    'Exit if another process has already cancelled workbook close
        If Cancel Then Exit Sub

    'Release the Application event manager
        Set gDP_Manager = Nothing

    'Remove DatePicker right-click command-bar entries
        M_ContextMenu_Remove

    'Remove the DatePicker keyboard shortcut assignment
        M_KeyboardShortcut_Remove

    'Stop any active live-clock timer
        M_Timer_Stop

    'Close any loaded DatePicker form
        DP_Close

    'Purge all DatePicker grid icons from open workbooks
        M_GridIcon_PurgeAll

    'Clear any suppressed teardown error
        Err.Clear

    'Restore normal error handling
        On Error GoTo 0

End Sub
```

This event should not set `Cancel`. It should only clean up.

---

## ⚠️ Close-cancel caveat

<p align="left">
  <img alt="Caveat" src="https://img.shields.io/badge/caveat-Excel_close_prompt-orange">
  <img alt="Behavior" src="https://img.shields.io/badge/behavior-known-lightgrey">
</p>

Excel can fire `BeforeClose`, then later let the user cancel the close from a save prompt. If that happens, cleanup may already have run while the workbook remains open.

In that case, run:

```vb
DP_Start
```

or:

```vb
DP_RepairRuntime
```

`DP_RepairRuntime` is more aggressive and is preferred when Excel events or icons may be stale.

---

## ✅ Lifecycle checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-lifecycle-brightgreen">
  <img alt="Events" src="https://img.shields.io/badge/events-minimal-blue">
</p>

- ✅ `Workbook_Open` calls `DP_Start`
- ✅ `BeforeSave` closes form and purges grid icons
- ✅ `BeforePrint` closes form and purges grid icons
- ✅ `BeforeClose` removes context menu, keyboard shortcut, timer, manager, form, and icons
- ✅ no workbook-level selection-change logic duplicates the manager
- ✅ `DP_RepairRuntime` is available as a manual recovery macro
