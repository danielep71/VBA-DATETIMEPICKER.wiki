# 🚀 Getting Started

<p align="left">
  <img alt="Start" src="https://img.shields.io/badge/Start-Quick_start-217346">
  <img alt="Workflow" src="https://img.shields.io/badge/Workflow-Import_start_show-blue">
  <img alt="Shortcut" src="https://img.shields.io/badge/Shortcut-Ctrl_%2B_Shift_%2B_D-orange">
  <img alt="Audience" src="https://img.shields.io/badge/Audience-Excel_VBA_developers-6f42c1">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

This page gives you the shortest safe path from imported source files to a working Date / Time Picker in Excel.

> 💡 **Just want to use the picker, not develop with it?** You don't need the steps below. Install the prebuilt add-in instead — download the `.xlam` asset from the [latest release](https://github.com/danielep71/VBA-DATETIMEPICKER/releases/latest), verify its SHA-256 against the value published there, and enable it (see the **Installing the prebuilt add-in** section of [Installation and Import](Installation-and-Import)). The asset name carries the version as `DATETIMEPICKER.vX.Y.Z.xlam` — for the current release, `DATETIMEPICKER.v1.2.2.xlam` — so take the exact filename from the Release page. The rest of this page is for embedding the picker into your own VBA project.

---

## 📌 What you need

<p align="left">
  <img alt="Requirements" src="https://img.shields.io/badge/Requirements-Excel_VBA-217346">
  <img alt="Forms" src="https://img.shields.io/badge/MSForms-Required-blue">
  <img alt="Platform" src="https://img.shields.io/badge/Platform-Windows_recommended-orange">
</p>

The component is designed for Microsoft Excel VBA and uses MSForms controls. The core picker is VBA/MSForms-based. Optional visual styling, mouse positioning, and borderless drag movement use Windows API calls where available.

Source files required to compile:

```text
src/modules/M_DatePicker.bas
src/classes/cDatePickerManager.cls
src/classes/cDatePickerLabelHook.cls
src/forms/UF_DatePicker.frm
src/forms/UF_DatePicker.frx    # include if your exported form created one
demo/M_DP_DEMO.bas
demo/M_DEMO_BUILDER.bas
src/ribbon/customUI.xml         # optional RibbonX layout, with _rels/ and images/
```

> [!IMPORTANT]
> The two `demo/` modules are not optional. `M_DatePicker` exposes the Ribbon
> demo command, which calls `DP_Demo_EnsureDemoSheet` in `M_DP_DEMO.bas`, which
> in turn calls `M_DEMO_BUILDER.bas`. Omitting them leaves an unresolved
> reference at **Debug → Compile VBAProject**.
>
> Production source depending on demonstration source is recorded as current
> fact rather than intended architecture; removing that dependency is
> [#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86).

If your exported form references a `.frx` companion file, keep the `.frm` and `.frx` together. GitHub source control should preserve both.

---

## 🧩 Basic runtime model

<p align="left">
  <img alt="Runtime" src="https://img.shields.io/badge/Runtime-Manager_plus_form-6f42c1">
  <img alt="Mode" src="https://img.shields.io/badge/Mode-Modeless-blue">
  <img alt="Events" src="https://img.shields.io/badge/Events-Application_level-orange">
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
DP_Show opens UF_DatePicker modelessly
```

The manager keeps the in-grid icon, context behavior, and open form synchronized with the current Excel context.

---

## 🛠️ Minimal startup

<p align="left">
  <img alt="Startup" src="https://img.shields.io/badge/Startup-DP_Start-217346">
  <img alt="Location" src="https://img.shields.io/badge/Location-ThisWorkbook-blue">
</p>

Add this to `ThisWorkbook`:

```vb
Option Explicit

Private Sub Workbook_Open()

    On Error GoTo StartFailed
    DP_Start
    Exit Sub

StartFailed:
    Debug.Print "DP_Start failed | " & VBA.CStr(Err.Number) & " | " & Err.Description
    Err.Clear

End Sub
```

This starts the manager and synchronizes configured entry points such as right-click menu, keyboard shortcut, and in-grid icon behavior. If RibbonX is included, Ribbon buttons can call the public Ribbon callbacks in the standard module.

> [!NOTE]
> Do not wrap `DP_Start` in a bare `On Error Resume Next`. A failed start raises
> with the original error and the step that produced it, and rolls back what it
> had already registered. Suppressing that discards the only explanation you
> will get for a picker that never appeared.
>
> A second copy in the same Excel session is **not** a failure: `DP_Start`
> detects that another provider owns the session, reports it and exits without
> touching the shortcut, the menu or the icons. The workbook simply has no
> picker. See [Workbook Lifecycle](Workbook-Lifecycle).

---

## 🖱️ Open the picker manually

<p align="left">
  <img alt="Entry_Point" src="https://img.shields.io/badge/Entry-DP_Show-217346">
  <img alt="Callback" src="https://img.shields.io/badge/Callback-DP_Click-blue">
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

For Excel UI callbacks such as shapes and context-menu entries, use `DP_Click`, the public wrapper the project assigns to those surfaces; it delegates to `DP_OpenForActiveCell`, which calls `DP_Show`. The `Ctrl + Shift + D` shortcut is bound directly to `DP_OpenForActiveCell`. Ribbon buttons call the Ribbon callbacks — `Ribbon_ShowPicker` (which calls `DP_Show`), `Ribbon_Reset` and `Ribbon_Demo` — whose names must match the `onAction` attributes in `customUI.xml` exactly.

---

## 🧯 Repair the runtime after interrupted macros

<p align="left">
  <img alt="Repair" src="https://img.shields.io/badge/Repair-DP_RepairRuntime-orange">
  <img alt="Events" src="https://img.shields.io/badge/Events-Re_enabled-217346">
  <img alt="Icons" src="https://img.shields.io/badge/Icons-Purged-blue">
</p>

If Excel events were disabled by another macro, the in-grid icon may stop refreshing. Run:

```vb
DP_RepairRuntime
```

This is designed for interactive repair, startup, testing, and demo scenarios.

Repair runs the same cleanup transaction as shutdown — every step attempted even
after an earlier one fails, each outcome recorded — and rebuilds the runtime only
if that cleanup proved clean. It never releases the provider lease, because
repair means the same provider continues to own the session. It also forces
`Application.EnableEvents` back to `True` deliberately, which is the one
documented exception to preserving the caller's event state: a caller that left
events off is the usual reason repair is needed.

---

## ✅ First validation checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/Checklist-First_run-brightgreen">
  <img alt="Scope" src="https://img.shields.io/badge/Scope-Smoke_test-blue">
</p>

After import and startup:

- ✅ `DP_Start` runs without error
- ✅ `Ctrl + Shift + D` opens or refreshes the picker while keyboard integration is enabled (the default)
- ✅ right-click menu entry appears when right-click integration is enabled
- ✅ in-grid icon appears or moves near eligible date cells when in-grid integration is enabled
- ✅ `DP_Show` opens the form modelessly
- ✅ Today writes a date-only value
- ✅ the footer Time action writes a date-time value
- ✅ `DP_Close` closes the form without leaving visible artifacts
- ✅ `DP_RepairRuntime` restores behavior after deliberately setting `Application.EnableEvents = False`
- ✅ Ribbon `Show Picker`, `Reset` and `Demo` buttons work when RibbonX is included
- ✅ borderless form can be moved from the custom drag surface when WinAPI capability is available
