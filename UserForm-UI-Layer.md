# 🖼️ UserForm UI Layer

<p align="left">
  <img alt="Form" src="https://img.shields.io/badge/form-UF_DatePicker-217346">
  <img alt="UI" src="https://img.shields.io/badge/UI-runtime_built-blue">
  <img alt="Mode" src="https://img.shields.io/badge/mode-modeless-6f42c1">
  <img alt="Drag" src="https://img.shields.io/badge/borderless_drag-supported-217346">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

`UF_DatePicker` is the visible UI layer. It is mostly built at runtime and is responsible for the user's interaction with dates, settings, and shortcuts.

---

## 🧱 Form sections

<p align="left">
  <img alt="Sections" src="https://img.shields.io/badge/sections-header_grid_panels_footer-217346">
  <img alt="Controls" src="https://img.shields.io/badge/controls-runtime_MSForms-orange">
</p>

> [!NOTE]
> The form caption is `DP_FORM_CAPTION`, a `Private Const` in the form itself:
> `Date / Time Picker`, the same name the Ribbon group, the right-click entry and
> the message boxes use since `v1.2.3` ([#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88)). The caption is also how
> `M_Window_GetUserFormHwnd` finds the form's native window, so keep it
> non-blank and distinctive.

The form is composed of:

```text
Header
    Month / year captions
    Month / year arrows
    Compact settings icon

Weekday row
    Sunday/Monday and local/fixed captions

Day grid
    6 x 7 paired labels
    background label + text label per day

Picker panel
    reusable month/year selector

Settings panel
    MultiPage with Display / Behavior / Integration pages

Footer
    Today shortcut
    Time shortcut (writes date and current time)
    Settings icon in normal layout
```

---

## 🧩 Runtime control strategy

<p align="left">
  <img alt="Strategy" src="https://img.shields.io/badge/strategy-create_or_reuse-217346">
  <img alt="Helpers" src="https://img.shields.io/badge/helpers-UF_Ensure-blue">
</p>

The form uses helper routines to create or reuse runtime controls:

```text
UF_Ensure_Label
UF_Ensure_FrameLabel
UF_Ensure_FrameMultiPage
UF_Ensure_PageLabel
UF_Ensure_PageComboBox
UF_Ensure_PageCheckBox
```

This approach keeps the form source portable and avoids relying on manually designed controls for every UI element.

---

## 📅 Day grid design

<p align="left">
  <img alt="Grid" src="https://img.shields.io/badge/grid-6x7-217346">
  <img alt="Labels" src="https://img.shields.io/badge/labels-paired-blue">
  <img alt="Performance" src="https://img.shields.io/badge/performance-cached-brightgreen">
</p>

Each visible day cell uses two labels:

```text
Lbl_DayBg1 ... Lbl_DayBg42    # larger background / hit target
Lbl_Day1   ... Lbl_Day42      # visible day number text
```

The form caches these references in arrays for faster refresh and hover handling.

The grid always contains 42 cells, including leading and trailing adjacent-month days.

---

## 🗺️ Day-grid index map and fast repaint

<p align="left">
  <img alt="Lookup" src="https://img.shields.io/badge/lookup-index_map-217346">
  <img alt="Repaint" src="https://img.shields.io/badge/repaint-fast_path-brightgreen">
</p>

Hover and click routing both need to resolve a label name back to its day-cell index. Because each cell has two labels (background and text), `UF_DayGrid_BuildIndexMap` builds a single case-insensitive dictionary once, mapping **both** the background-label name and the text-label name to the same numeric day-cell index:

```text
Lbl_DayBg1 ─┐
            ├─→ day-cell index 1
Lbl_Day1   ─┘
```

This replaces the earlier approach of clearing and rebuilding a per-render date cache. Visual state is then applied through `UF_DayCell_ApplyDateStateFast`, a fast internal routine that paints a single day cell from already-resolved label references; a thin wrapper restores cached labels and raises a descriptive error if the day index is invalid.

Weekend-highlight and other render settings are cached for the duration of a full grid refresh so the same setting is not re-read per cell.

---

## 🖱️ Hover model

<p align="left">
  <img alt="Hover" src="https://img.shields.io/badge/hover-centralized-217346">
  <img alt="MouseLeave" src="https://img.shields.io/badge/MouseLeave-not_used-orange">
</p>

Hover state is centrally tracked by the form:

```vb
mHoveredDayCellIndex
mHoveredHeaderLabelName
mHoveredPickerItemIndex
mHoveredFooterActionName
mHoveredSettingsPanelLabelName
```

The hook class routes MouseMove events into the form. The form resets active hover state when the pointer moves over another surface or the form background.

MSForms raises no MouseLeave event, so there is no leave notification to react
to. `NotifyMouseLeft` was removed and no equivalent should be reintroduced:
hover is reset when the pointer arrives somewhere else, not when it departs.

---

## 🪟 Borderless drag surface

<p align="left">
  <img alt="Drag" src="https://img.shields.io/badge/drag-custom_header_surface-217346">
  <img alt="WinAPI" src="https://img.shields.io/badge/WinAPI-capability_based-blue">
</p>

When the native title bar is removed, the form should still be movable. The recommended design is to make only a passive header surface draggable.

Typical implementation:

```text
Lbl_HeaderBanner      → drag surface
Lbl_HeaderMonth       → click opens month panel
Lbl_HeaderYear        → click opens year panel
Month/year arrows     → navigation
Settings icon         → opens settings
```

The form exposes a public method such as:

```vb
UF_Form_BeginDrag
```

The label hook calls that method only for labels initialized with drag behavior enabled. The form then delegates movement to:

```vb
M_Window_BeginUserFormDrag
```

This keeps movement behavior separate from calendar logic and avoids accidental drags on active controls.

---

## ⚙️ Settings panel

<p align="left">
  <img alt="Settings" src="https://img.shields.io/badge/settings-in_form_overlay-6f42c1">
  <img alt="Pages" src="https://img.shields.io/badge/pages-Display_Behavior_Integration-217346">
</p>

The settings panel replaces a separate modal settings form. It contains:

- 🖼️ Display settings
- 🧭 Behavior settings
- 🔌 Integration settings

The settings are persisted only through the explicit Save action.

When layout or WinAPI styling changes, the form should be unloaded so that the next open rebuilds with the correct shell dimensions and window style.

---

## ⌨️ Keyboard behavior

<p align="left">
  <img alt="Keyboard" src="https://img.shields.io/badge/keyboard-supported-217346">
  <img alt="Overlay" src="https://img.shields.io/badge/overlay-Esc_hides_first-blue">
</p>

The form handles keyboard navigation directly. When an overlay panel is visible, `Esc` hides the overlay first rather than closing the whole picker.

Typical behavior:

```text
Arrow keys        move keyboard date
PageUp/PageDown   move month/year depending on Ctrl
Home/End          first/last day of displayed month
M                 month picker
Y                 year picker
T                 today
N                 now
Enter/Space       select keyboard date
Esc               hide overlay or close picker
```

---

## ✅ UI checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-UI-brightgreen">
  <img alt="Quality" src="https://img.shields.io/badge/quality-runtime_safe-blue">
</p>

- ✅ form caption comes from the `DP_FORM_CAPTION` constant
- ✅ runtime controls are created through ensure helpers
- ✅ labels receive clean `StdFont` objects to avoid stale font states
- ✅ hover reset is centralized in the form
- ✅ borderless drag is assigned only to passive header surfaces
- ✅ settings panel is an overlay, not a modal separate form
- ✅ live clock updates only the time label, not the whole form
- ✅ form teardown releases hooks, caches, timers, and hover state
