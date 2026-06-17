# 📦 Installation and Import

<p align="left">
  <img alt="Install" src="https://img.shields.io/badge/install-source_import-217346">
  <img alt="Add-in" src="https://img.shields.io/badge/add--in-.xlam_available-6f42c1">
  <img alt="Project" src="https://img.shields.io/badge/project-Excel_VBA-blue">
  <img alt="Compatibility" src="https://img.shields.io/badge/compatibility-workbook_or_addin-6f42c1">
  <img alt="Ribbon" src="https://img.shields.io/badge/RibbonX-optional-orange">
</p>

This page explains how to import the Date / Time Picker into an Excel VBA project and preserve the source layout cleanly in GitHub.

---

## 🗂️ Recommended repository structure

<p align="left">
  <img alt="Structure" src="https://img.shields.io/badge/structure-src_demo_assets-217346">
  <img alt="Source_Control" src="https://img.shields.io/badge/source_control-GitHub_ready-blue">
</p>

Recommended layout:

```text
VBA-DATETIMEPICKER/
├─ src/
│  ├─ modules/
│  │  └─ M_DatePicker.bas
│  ├─ classes/
│  │  ├─ cDatePickerManager.cls
│  │  └─ cDatePickerLabelHook.cls
│  ├─ forms/
│  │  ├─ UF_DatePicker.frm
│  │  └─ UF_DatePicker.frx
│  └─ ribbon/
│     └─ customUI.xml          # optional RibbonX layout
├─ demo/
│  └─ DatePicker Demo.xlsm
├─ assets/
│  ├─ datepicker-main.png
│  ├─ datepicker-settings.png
│  └─ datepicker-ingrid.png
├─ README.md
├─ LICENSE
└─ wiki/
```

The `.frx` file is only present when the form export needs binary companion storage. If the `.frm` contains an `OleObjectBlob = "UF_DatePicker.frx":0000` reference, the `.frx` file must be committed with the `.frm` file.

---

## 📥 Import order

<p align="left">
  <img alt="Import" src="https://img.shields.io/badge/import-safe_order-brightgreen">
  <img alt="Forms" src="https://img.shields.io/badge/forms-with_frx-orange">
</p>

A safe import order is:

1. Import `M_DatePicker.bas`
2. Import `cDatePickerManager.cls`
3. Import `cDatePickerLabelHook.cls`
4. Import `UF_DatePicker.frm`
5. Ensure `UF_DatePicker.frx` is in the same folder during import if present
6. Compile the VBA project
7. Add workbook lifecycle hooks
8. Add RibbonX `customUI.xml` if Ribbon buttons are required
9. Run `DP_Start`

In the VBE, use:

```text
File → Import File...
```

Then select each exported source file.

---
---

## 🧩 Installing the prebuilt add-in (`.xlam`)

<p align="left">
  <img alt="Add-in" src="https://img.shields.io/badge/add--in-.xlam-6f42c1">
  <img alt="Audience" src="https://img.shields.io/badge/audience-end_users-217346">
  <img alt="Source" src="https://img.shields.io/badge/source-no_VBA_needed-blue">
</p>

For end users who want the picker available across Excel without importing source, install the packaged add-in instead:

1. Download `DATETIMEPICKER.xlam` from the [latest release](https://github.com/danielep71/vba-datetimepicker/releases/latest).
2. Right-click the file → **Properties** → tick **Unblock** → **OK** (clears the downloaded-from-internet block that otherwise prevents macros from running).
3. In Excel: **File → Options → Add-ins → Manage: Excel Add-ins → Go… → Browse…**, select the `.xlam`, and tick it in the list.
4. The picker is then available through its Ribbon button, right-click entry, and `Ctrl + Shift + D` in every workbook.

The `.xlam` is a binary build artifact and is **not tracked in source control** — it is published only as a release asset. To embed the picker inside a workbook you redistribute, use the source-import path above so the code travels with your file.

---

## 🎛️ Optional RibbonX import

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/RibbonX-optional-217346">
  <img alt="Callbacks" src="https://img.shields.io/badge/callbacks-standard_module-blue">
</p>

Ribbon support has two parts:

```text
VBA callbacks      → Public Sub procedures in a standard module
Ribbon layout      → customUI.xml inside the workbook or add-in package
```

The VBA callbacks should remain public and thin:

```vb
Ribbon_ShowPicker
Ribbon_Reset
Ribbon_Demo
```

The RibbonX `onAction` names must match the public callback names exactly.

If the demo workbook contains a `DATE PICKER DEMO` worksheet, the Ribbon demo button should toggle it:

```text
Demo sheet hidden      → show and activate it
Demo sheet visible     → hide it very hidden
```

Do not hide the demo sheet during `Workbook_BeforeSave` if AutoSave is used, because AutoSave can fire while the user is actively using the demo surface.



## 🧱 Class instancing

<p align="left">
  <img alt="Class" src="https://img.shields.io/badge/class-cDatePickerManager-6f42c1">
  <img alt="Instancing" src="https://img.shields.io/badge/instancing-Private_recommended-217346">
  <img alt="Scope" src="https://img.shields.io/badge/scope-internal_controller-blue">
</p>

If `cDatePickerManager` is intended to be internal to the workbook/add-in, set its class module property:

```text
Instancing = Private
```

When exported, this appears as:

```vb
Attribute VB_Exposed = False
```

This matches the hook class and avoids exposing the manager as part of an external object model.

Keep the manager exposed only if you intentionally provide it as a public automation surface.

---

## 🧪 Compile immediately after import

<p align="left">
  <img alt="Validation" src="https://img.shields.io/badge/validation-compile_first-orange">
  <img alt="Safety" src="https://img.shields.io/badge/safety-catch_missing_names-blue">
</p>

After import, run:

```text
Debug → Compile VBAProject
```

Compilation should catch:

- missing module/class/form names
- stale settings variable names
- missing references
- bad public/private visibility
- unresolved enums or constants
- broken form/code-behind imports

---

## 🧷 References

<p align="left">
  <img alt="References" src="https://img.shields.io/badge/references-standard_Excel-217346">
  <img alt="MSForms" src="https://img.shields.io/badge/MSForms-required-blue">
</p>

The project depends on the normal Excel VBA environment and MSForms. Typical references include:

```text
Visual Basic For Applications
Microsoft Excel Object Library
OLE Automation
Microsoft Office Object Library
Microsoft Forms 2.0 Object Library
```

The Forms reference is normally added automatically when a UserForm is present.

---

## 🧹 After import cleanup

<p align="left">
  <img alt="Cleanup" src="https://img.shields.io/badge/cleanup-recommended-brightgreen">
  <img alt="Runtime" src="https://img.shields.io/badge/runtime-fresh_start-217346">
</p>

After importing or replacing source files:

```vb
DP_RepairRuntime
```

This is a useful first-run command because it resets the manager, re-enables events, purges stale grid icons, and refreshes the current worksheet context.
