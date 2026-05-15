# 🏗️ Architecture

<p align="left">
  <img alt="Architecture" src="https://img.shields.io/badge/architecture-manager_module_form_hooks_ribbon-6f42c1">
  <img alt="Pattern" src="https://img.shields.io/badge/pattern-separation_of_concerns-217346">
  <img alt="Runtime" src="https://img.shields.io/badge/runtime-Excel_integrated-blue">
</p>

The Date / Time Picker is organized as a small Excel/VBA runtime component, not a single monolithic UserForm.

---

## 🧱 Component map

<p align="left">
  <img alt="Map" src="https://img.shields.io/badge/map-core_components-217346">
  <img alt="Layers" src="https://img.shields.io/badge/layers-runtime_plus_Ribbon-blue">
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
  <img alt="Design" src="https://img.shields.io/badge/design-clear_ownership-217346">
  <img alt="Maintainability" src="https://img.shields.io/badge/maintainability-high-brightgreen">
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
  <img alt="Sequence" src="https://img.shields.io/badge/sequence-startup_to_selection-217346">
  <img alt="Events" src="https://img.shields.io/badge/events-Application_level-orange">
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
  <img alt="Cleanup" src="https://img.shields.io/badge/cleanup-layered-orange">
  <img alt="Artifacts" src="https://img.shields.io/badge/artifacts-transient-blue">
</p>

Transient artifacts include:

- modeless UserForm
- live-clock timer
- right-click menu entries
- keyboard shortcut assignment
- in-grid worksheet shapes
- manager event hooks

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
  <img alt="Rationale" src="https://img.shields.io/badge/rationale-enterprise_workbooks-217346">
  <img alt="UX" src="https://img.shields.io/badge/UX-worksheet_native-blue">
</p>

A modal calendar widget is simpler, but less useful in real Excel workflows. This project is designed for:

- repeated cell-by-cell date entry
- modeless operation
- context-sensitive activation
- safe cleanup in workbooks with many sheets
- settings persistence
- keyboard access
- controlled integration with Excel UI surfaces

The architecture is therefore intentionally broader than a standalone UserForm.
