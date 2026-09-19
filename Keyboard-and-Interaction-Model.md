# ⌨️ Keyboard and Interaction Model

<p align="left">
  <img alt="Keyboard" src="https://img.shields.io/badge/keyboard-supported-217346">
  <img alt="Modeless" src="https://img.shields.io/badge/modeless-yes-blue">
  <img alt="Accessibility" src="https://img.shields.io/badge/accessibility-mouse_plus_keys-6f42c1">
  <img alt="Shortcut" src="https://img.shields.io/badge/Ctrl_%2B_Shift_%2B_D-global_launch-orange">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

The Date / Time Picker supports mouse and keyboard workflows. This is important for real spreadsheet users who alternate between cell selection, data entry, and navigation.

---

## 🧭 Global launch shortcut

<p align="left">
  <img alt="Launch" src="https://img.shields.io/badge/launch-Ctrl_%2B_Shift_%2B_D-orange">
  <img alt="Callback" src="https://img.shields.io/badge/callback-DP_Show_or_DP_Click-blue">
</p>

The default global keyboard shortcut is:

```text
Ctrl + Shift + D
```

It should route to the same open path used by Ribbon, context menu, and grid icon actions.

---

## 📅 Form navigation keys

<p align="left">
  <img alt="Navigation" src="https://img.shields.io/badge/navigation-calendar-217346">
  <img alt="Scope" src="https://img.shields.io/badge/scope-inside_form-blue">
</p>

Typical form-level behavior:

```text
Left / Right       previous / next day
Up / Down          previous / next week
PageUp             previous month
PageDown           next month
Ctrl + PageUp      previous year
Ctrl + PageDown    next year
Home               first day of displayed month
End                last day of displayed month
Enter / Space      select keyboard-highlighted date
Esc                close picker or hide overlay first
```

---

## 🧩 Overlay behavior

<p align="left">
  <img alt="Overlay" src="https://img.shields.io/badge/overlay-month_year_settings-6f42c1">
  <img alt="Esc" src="https://img.shields.io/badge/Esc-hide_first-217346">
</p>

When an overlay is visible:

```text
Settings panel visible  → Esc hides settings panel
Picker panel visible    → Esc hides picker panel
No overlay visible      → Esc closes DatePicker
```

This avoids accidentally closing the picker when the user only intended to dismiss an overlay.

---

## 🔤 Letter shortcuts

<p align="left">
  <img alt="Letters" src="https://img.shields.io/badge/letters-M_Y_T_N-217346">
  <img alt="Modifiers" src="https://img.shields.io/badge/modifiers-Ctrl_Alt_ignored-orange">
</p>

Letter shortcuts are available when Ctrl and Alt are not pressed:

```text
M    open month picker
Y    open year picker
T    write today
N    write now
```

Ctrl/Alt combinations are ignored so the form does not steal broader Excel or add-in shortcuts.

---

## 🖱️ Mouse interaction

<p align="left">
  <img alt="Mouse" src="https://img.shields.io/badge/mouse-hover_click-217346">
  <img alt="Targets" src="https://img.shields.io/badge/targets-larger_day_cells-blue">
</p>

The day grid uses paired labels to make interaction easier:

```text
small text label      visible day number
larger back label     larger hover/click target
```

Clicking either label routes to the same day-cell action.

---

## ✅ Interaction checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-interaction-brightgreen">
  <img alt="UX" src="https://img.shields.io/badge/UX-smooth-blue">
</p>

- ✅ keyboard shortcuts work without forcing modal workflow
- ✅ overlay panels handle Esc before the full form closes
- ✅ day cells are large enough for practical mouse use
- ✅ hover state resets when the pointer leaves active surfaces
- ✅ Today and Now are accessible by both mouse and keyboard
- ✅ global shortcut is bound only when explicitly enabled, never as a fallback
