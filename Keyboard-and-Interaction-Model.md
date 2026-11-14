# ⌨️ Keyboard and Interaction Model

<p align="left">
  <img alt="Keyboard" src="https://img.shields.io/badge/keyboard-supported-217346">
  <img alt="Modeless" src="https://img.shields.io/badge/modeless-yes-blue">
  <img alt="Accessibility" src="https://img.shields.io/badge/accessibility-mouse_plus_keys-6f42c1">
  <img alt="Shortcut" src="https://img.shields.io/badge/Ctrl_%2B_Shift_%2B_D-global_launch-orange">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

The Date / Time Picker supports mouse and keyboard workflows. This is important for real spreadsheet users who alternate between cell selection, data entry, and navigation.

---

## 🧭 Global launch shortcut

<p align="left">
  <img alt="Launch" src="https://img.shields.io/badge/launch-Ctrl_%2B_Shift_%2B_D-orange">
  <img alt="Callback" src="https://img.shields.io/badge/callback-DP__OpenForActiveCell-blue">
</p>

The default global keyboard shortcut is:

```text
Ctrl + Shift + D
```

It is registered through `Application.OnKey` using the key string
`DP_KEYBOARD_SHORTCUT_KEY`, currently `"^+d"`, and bound to a workbook-qualified
`DP_OpenForActiveCell` — the same ActiveCell-based open path the Ribbon, context
menu and grid icon reach.

The qualification matters: the bound name includes the host workbook, so renaming
or moving the host invalidates the registration until it is re-registered.

The shortcut is **on by default** (`DP_DEFAULT_ENABLE_KEYBOARD = True`). The
settings panel has no checkbox for it; to turn it off, call:

```vb
M_Settings_SetEnableKeyboardShortcut False
```

This saves `EnableKeyboardShortcut` under the `Features` registry section, so the
choice survives later sessions, and immediately restores `Ctrl + Shift + D` to
Excel's default handling. `M_Settings_SetEnableKeyboardShortcut True` binds it
again. The setter does not check runtime ownership and the binding is
session-wide, so call it from the copy that owns the runtime.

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
Ctrl + PageUp      back twelve months
Ctrl + PageDown    forward twelve months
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

This avoids accidentally closing the picker when the user only intended to
dismiss an overlay.

> [!NOTE]
> While an overlay is visible, **Esc is the only key the form handles**. Arrows,
> PageUp/PageDown, Home/End, Enter, Space and the letter shortcuts are all
> ignored until the overlay is dismissed. That is deliberate — an overlay owns
> the interaction while it is open — but it means keyboard navigation appears to
> stop responding rather than doing something unexpected.
>
> The settings panel is checked before the picker panel, so if both were somehow
> visible, Esc would dismiss the settings panel first.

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

MSForms raises no MouseLeave event, so hover is not cleared on departure. The
form resets hover state when the pointer **arrives** somewhere else, including
the form background — see [[UserForm UI layer|UserForm-UI-Layer]].

---

## ✅ Interaction checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-interaction-brightgreen">
  <img alt="UX" src="https://img.shields.io/badge/UX-smooth-blue">
</p>

- ✅ keyboard shortcuts work without forcing modal workflow
- ✅ overlay panels handle Esc before the full form closes
- ✅ day cells are large enough for practical mouse use
- ✅ hover state resets when the pointer arrives on another surface
- ✅ the Today and Time footer actions are reachable by mouse and by `T` / `N`
- ✅ global shortcut is bound while its setting is enabled (the default) and never as a fallback for other disabled entry points
