# 🏗️ Architecture

<p align="left">
  <img alt="Architecture" src="https://img.shields.io/badge/Architecture-Manager_module_form_hooks_ribbon-6f42c1">
  <img alt="Pattern" src="https://img.shields.io/badge/Pattern-Separation_of_concerns-217346">
  <img alt="Runtime" src="https://img.shields.io/badge/Runtime-Excel_integrated-blue">
</p>

> **Applies to:** `v1.2.0` &nbsp;·&nbsp; **Reviewed commit:** [`6435c91`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/6435c9170f1707a6269f2e307d158a0faf0cae21)

The Date / Time Picker is organized as a small Excel/VBA runtime component rather than a single monolithic UserForm.

---

## 🧱 Component map

<p align="left">
  <img alt="Map" src="https://img.shields.io/badge/Map-Core_components-217346">
  <img alt="Layers" src="https://img.shields.io/badge/Layers-Runtime_plus_Ribbon-blue">
</p>

```mermaid
flowchart TD
    A[Excel Application Events] --> B[cDatePickerManager]
    B --> C[M_DatePicker]
    C --> D[UF_DatePicker]
    D --> E[cDatePickerLabelHook]
    E --> D
    C --> F[Settings Registry]
    C --> G[Context Menu]
    C --> H[Keyboard Shortcut]
    C --> I[In-grid Icon]
    C --> J[Timer]
    C --> K[WinAPI Helpers]
    C --> L[Ribbon Callbacks]
    K --> M[Borderless Drag Helper]
```

---

## 🧭 Responsibility split

<p align="left">
  <img alt="Design" src="https://img.shields.io/badge/Design-Clear_ownership-217346">
  <img alt="Maintainability" src="https://img.shields.io/badge/Maintainability-High-brightgreen">
</p>

### `M_DatePicker.bas`

Owns shared runtime infrastructure:

- public API macros
- manager bootstrap
- settings persistence
- write-back policy
- context-menu integration
- keyboard shortcut integration
- Ribbon callback entry points
- grid-icon infrastructure
- live timer infrastructure
- WinAPI helpers
- borderless form drag helper
- form bridge state

### `cDatePickerManager.cls`

Owns Excel event orchestration:

- `SheetSelectionChange`
- `SheetChange`
- `WorkbookBeforeSave`
- `WorkbookBeforePrint`
- `WorkbookBeforeClose`
- workbook/window/sheet activation changes
- reentrancy guards
- high-frequency UI refresh policy

### `UF_DatePicker.frm`

Owns visible UI:

- header
- weekday row
- day grid
- month/year picker panel
- settings panel
- footer
- keyboard navigation
- live clock label update
- hover state tracking

### `cDatePickerLabelHook.cls`

Owns runtime label events:

- click routing
- hover routing
- optional MouseDown routing for borderless drag surfaces
- no business logic
- no form layout decisions

---

## 🔁 Runtime sequence

<p align="left">
  <img alt="Sequence" src="https://img.shields.io/badge/Sequence-Startup_to_selection-217346">
  <img alt="Events" src="https://img.shields.io/badge/Events-Application_level-orange">
</p>

Typical startup:

```text
Workbook_Open
    ↓
DP_Start
    ↓
M_Picker_EnsureManager
    ↓
cDatePickerManager created and hooked
    ↓
Context menu / keyboard / grid icon synchronized
    ↓
Current ActiveCell context refreshed
```

Typical open:

```text
User clicks Ribbon button / context menu / grid icon / Ctrl + Shift + D shortcut
    ↓
DP_Click
    ↓
DP_Show
    ↓
ActiveCell date resolved
    ↓
UF_DatePicker loaded and shown modelessly
```

Typical selection:

```text
User clicks day cell
    ↓
cDatePickerLabelHook routes action
    ↓
UF_PickerPanel_HandleAction
    ↓
M_DatePolicy_CanSelectDate
    ↓
M_Picker_SelectDate
    ↓
M_WriteBack_Apply
    ↓
UF_DP_AfterSuccessfulSelection
```

---

## 🧹 Cleanup architecture

<p align="left">
  <img alt="Cleanup" src="https://img.shields.io/badge/Cleanup-Layered-orange">
  <img alt="Artifacts" src="https://img.shields.io/badge/Artifacts-Transient-blue">
</p>

Transient artifacts include:

- Modeless UserForm
- Live-clock timer
- Right-click menu entries
- Keyboard shortcut assignment
- In-grid worksheet shapes
- Manager event hooks

Cleanup is intentionally layered:

```text
Close picker only       → DP_Close
Feature disabled        → remove specific integration artifact
Save / print            → optional transient cleanup, depending on workbook policy
Workbook close          → hide demo sheet, remove manager, menu, shortcut, timer, form, icons
Repair                  → re-enable events + purge icons + recreate manager
Ribbon demo toggle      → show visible demo sheet, or hide it if already visible
```

---

## 🧠 Why this is not a modal calendar widget

<p align="left">
  <img alt="Rationale" src="https://img.shields.io/badge/Rationale-Enterprise_workbooks-217346">
  <img alt="UX" src="https://img.shields.io/badge/UX-Worksheet_native-blue">
</p>

A modal calendar widget is simpler, but less useful in real Excel workflows. This project is designed for:

- Repeated cell-by-cell date entry
- Modeless operation
- Context-sensitive activation
- Safe cleanup in workbooks with many sheets
- Settings persistence
- Keyboard access
- Controlled integration with Excel UI surfaces

The architecture is therefore intentionally broader than a standalone UserForm.

---

## 🗂️ Why the module is a single file

<p align="left">
  <img alt="Rationale" src="https://img.shields.io/badge/Rationale-Import_friction-217346">
  <img alt="Trade-off" src="https://img.shields.io/badge/Trade--off-Deliberate-blueviolet">
</p>

`M_DatePicker.bas` is large and could be split into several smaller modules that would be easier
to navigate and maintain. It is kept as a **single module on purpose**.

The project's primary goal is to be usable in **locked-down environments where add-ins cannot be
installed** — the picker is embedded by importing its source directly into a workbook. Every
additional `.bas` is another manual `File → Import File…` step for the person doing that, and
another file they can forget, misplace, or import in the wrong order. Keeping the runtime in one
module:

- Minimizes the number of files to import when embedding the picker
- Removes any risk of a partial or out-of-order import
- Keeps the embeddable surface as small as possible

This is a deliberate trade-off: it accepts higher maintenance effort inside the module
(navigation, refactoring) in exchange for the lowest possible import friction for users who
cannot install an add-in. The in-file banner doc-blocks and section dividers exist partly to
offset that maintenance cost.
