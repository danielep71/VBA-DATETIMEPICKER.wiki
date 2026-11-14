# 🏗️ Architecture

<p align="left">
  <img alt="Architecture" src="https://img.shields.io/badge/Architecture-Manager_module_form_hooks_ribbon-6f42c1">
  <img alt="Pattern" src="https://img.shields.io/badge/Pattern-Separation_of_concerns-217346">
  <img alt="Runtime" src="https://img.shields.io/badge/Runtime-Excel_integrated-blue">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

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
    L --> N[M_DP_DEMO]
    N --> O[M_DEMO_BUILDER]
```

The edge from the Ribbon callbacks into `M_DP_DEMO` is a dependency of the
current source, not of the intended design: `Ribbon_Demo` calls
`DP_Demo_EnsureDemoSheet`, so `src/` does not compile without `demo/`. Removing
that edge is [#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86).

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
- `SheetBeforeRightClick` — restores a missing right-click entry before the cell
  menu opens, reclaiming a vanished lease only for the copy that still holds its
  owner token ([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113));
  see [[Manager and Events|Manager-and-Events]]
- `SheetActivate`
- `WorkbookActivate`
- `WorkbookDeactivate`
- `WorkbookBeforeSave`
- `WorkbookBeforePrint`
- `WorkbookBeforeClose`
- `WindowActivate`
- `WindowDeactivate`
- `WindowResize`
- `NewWorkbook`
- reentrancy guards
- high-frequency UI refresh policy

All of these are handled through a single `WithEvents Excel.Application`
reference, which is why exactly one manager can be hooked at a time.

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
Context menu / grid icon  → DP_Click → DP_OpenForActiveCell → DP_Show
Ctrl + Shift + D          → DP_OpenForActiveCell → DP_Show
Ribbon Show Picker        → Ribbon_ShowPicker → DP_Show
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
Workbook close          → DP_Stop
Repair                  → DP_RepairRuntime
Ribbon demo toggle      → decide from the state before the sheet is ensured
```

### Teardown is a transaction

`DP_Stop` and `DP_RepairRuntime` do not simply call the removal helpers in
sequence. Every cleanup step is attempted even after an earlier one fails, each
outcome is recorded, and the provider lease is released **last** — only once the
critical steps are proven clean. A lease-bar deletion that cannot be verified
retains the local ownership token rather than discarding it, so a failed shutdown
does not surrender the proof a later retry needs.

Startup is deliberately asymmetric. A fresh `DP_Start` that fails rolls back its
own work and releases the lease it acquired; a repeated `DP_Start` into a runtime
that already owned the lease preserves that runtime, and never releases a lease
that pre-existed the call. `DP_RepairRuntime` never releases the lease at all.

> [!IMPORTANT]
> Do not hand-roll teardown from the individual helpers. Doing so bypasses
> ownership verification, leaves the lease held for the rest of the Excel
> session, and declares cleanup successful without checking any of it.

### Ownership of shared artifacts

Two artifacts are shared with the Excel process rather than owned outright by the
component, so both are proven before they are touched.

Grid-icon shapes carry a durable marker in `AlternativeText`. The `DP_GridIcon`
name selects candidates; the marker proves ownership:

```text
DatePicker Grid Entry Point                                     legacy
DatePicker Grid Entry Point | dp-owner-v1=<provider-token>      current
```

A blank, malformed or unknown-schema marker fails closed — the shape is never
moved, resized, rebound, re-marked or deleted, and creation refuses rather than
promoting over it.

Live-clock registrations carry their own identity. Each tick is scheduled with
`LatestTime = EarliestTime + 30 seconds`, and cancellation matches the exact
`EarliestTime` and `Procedure` that were scheduled. A cancellation that fails
retains that registration and refuses a restart until it can be shown to be gone.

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

> [!IMPORTANT]
> The current source does not achieve that goal. `M_DatePicker` reaches
> `DP_Demo_EnsureDemoSheet` in `demo/M_DP_DEMO.bas`, which calls
> `demo/M_DEMO_BUILDER.bas`, so an embedder must import **three** modules plus
> the two classes and the form — and importing only the `src/` files produces an
> unresolved reference at compile time.
>
> That is exactly the partial-import failure this rationale exists to prevent,
> reintroduced through a dependency in the opposite direction. It was introduced
> during the `v1.2.0` cycle (it is absent at `v1.1.1`) and is recorded here as
> current fact rather than intended architecture; removing it is
> [#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86), under the
> module-boundary work in
> [#24](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/24).
