# 🚀 Getting Started

<p align="left">
  <img alt="Start" src="https://img.shields.io/badge/start-quick_start-217346">
  <img alt="Workflow" src="https://img.shields.io/badge/workflow-import_start_show-blue">
  <img alt="Shortcut" src="https://img.shields.io/badge/shortcut-Ctrl_%2B_Shift_%2B_D-orange">
  <img alt="Audience" src="https://img.shields.io/badge/audience-Excel_VBA_developers-6f42c1">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

This page gives you the shortest safe path from imported source files to a working Date / Time Picker in Excel.

> 💡 **Just want to use the picker, not develop with it?** You don't need the steps below. Install the prebuilt add-in instead — download `DATETIMEPICKER.xlam` from the [latest release](https://github.com/danielep71/vba-datetimepicker/releases/latest) and enable it (see the **Installing the prebuilt add-in** section of [Installation and Import](Installation-and-Import)). The rest of this page is for embedding the picker into your own VBA project.

---

## 📌 What you need

<p align="left">
  <img alt="Requirements" src="https://img.shields.io/badge/requirements-Excel_VBA-217346">
  <img alt="Forms" src="https://img.shields.io/badge/MSForms-required-blue">
  <img alt="Platform" src="https://img.shields.io/badge/platform-Windows_recommended-orange">
</p>

The component is designed for Microsoft Excel VBA and uses MSForms controls. The core picker is VBA/MSForms-based. Optional visual styling, mouse positioning, and borderless drag movement use Windows API calls where available.

Minimum source files:

```text
src/modules/M_DatePicker.bas
src/classes/cDatePickerManager.cls
src/classes/cDatePickerLabelHook.cls
src/forms/UF_DatePicker.frm
src/forms/UF_DatePicker.frx    # include if your exported form created one
src/ribbon/customUI14.xml       # optional RibbonX layout
```

If your exported form references a `.frx` companion file, keep the `.frm` and `.frx` together. GitHub source control should preserve both.

---

## 🧩 Basic runtime model

<p align="left">
  <img alt="Runtime" src="https://img.shields.io/badge/runtime-manager_plus_form-6f42c1">
  <img alt="Mode" src="https://img.shields.io/badge/mode-modeless-blue">
  <img alt="Events" src="https://img.shields.io/badge/events-Application_level-orange">
</p>

The picker is not only a form. It works through a runtime chain:

```text
Workbook opens
    ↓
DP_Start
    ↓
M_Picker_EnsureManager
    ↓
cDatePickerManager hooks Excel Application events
    ↓
Selection changes / context changes refresh UI
    ↓
Ribbon / context menu / grid icon / Ctrl + Shift + D can open the picker
    ↓
DP_Show or DP_Click opens UF_DatePicker modelessly
```

The manager keeps the in-grid icon, context behavior, and open form synchronized with the current Excel context.

---

## 🛠️ Minimal startup

<p align="left">
  <img alt="Startup" src="https://img.shields.io/badge/startup-DP_Start-217346">
  <img alt="Location" src="https://img.shields.io/badge/location-ThisWorkbook-blue">
</p>

Add this to `ThisWorkbook`:

```vb
Option Explicit

Private Sub Workbook_Open()

    On Error Resume Next
    DP_Start
    Err.Clear
    On Error GoTo 0

End Sub
```

This starts the manager and synchronizes configured entry points such as right-click menu, keyboard shortcut, and in-grid icon behavior. If RibbonX is included, Ribbon buttons can call the public Ribbon callbacks in the standard module.

---

## 🖱️ Open the picker manually

<p align="left">
  <img alt="Entry_Point" src="https://img.shields.io/badge/entry-DP_Show-217346">
  <img alt="Callback" src="https://img.shields.io/badge/callback-DP_Click-blue">
</p>

Use:

```vb
DP_Show
```

or open it through one of the configured UI entry points:

```text
Ribbon button
Right-click menu
In-grid icon
Ctrl + Shift + D
```

For Excel UI callbacks such as shapes, context menu entries, and shortcuts, use the public callback wrapper configured by the project. Ribbon buttons should call the dedicated Ribbon callback, normally `Ribbon_ShowPicker`, which delegates to `DP_Show`.

---

## 🧯 Repair the runtime after interrupted macros

<p align="left">
  <img alt="Repair" src="https://img.shields.io/badge/repair-DP_RepairRuntime-orange">
  <img alt="Events" src="https://img.shields.io/badge/events-re_enabled-217346">
  <img alt="Icons" src="https://img.shields.io/badge/icons-purged-blue">
</p>

If Excel events were disabled by another macro, the in-grid icon may stop refreshing. Run:

```vb
DP_RepairRuntime
```

This is designed for interactive repair, startup, testing, and demo scenarios. It re-enables Excel events, purges stale grid icons, recreates the manager, and refreshes the current ActiveCell context.

---

## ✅ First validation checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-first_run-brightgreen">
  <img alt="Scope" src="https://img.shields.io/badge/scope-smoke_test-blue">
</p>

After import and startup:

- ✅ `DP_Start` runs without error
- ✅ `Ctrl + Shift + D` opens or refreshes the picker when keyboard integration is enabled
- ✅ right-click menu entry appears when right-click integration is enabled
- ✅ in-grid icon appears or moves near eligible date cells when in-grid integration is enabled
- ✅ `DP_Show` opens the form modelessly
- ✅ Today writes a date-only value
- ✅ Now writes a date-time value
- ✅ `DP_Close` closes the form without leaving visible artifacts
- ✅ `DP_RepairRuntime` restores behavior after deliberately setting `Application.EnableEvents = False`
- ✅ Ribbon `Show Picker`, `Repair Runtime`, and `Demo` callbacks work when RibbonX is included
- ✅ borderless form can be moved from the custom drag surface when WinAPI capability is available
