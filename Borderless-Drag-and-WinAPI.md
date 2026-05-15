# 🪟 Borderless Drag and WinAPI

<p align="left">
  <img alt="Drag" src="https://img.shields.io/badge/borderless_drag-supported-217346">
  <img alt="WinAPI" src="https://img.shields.io/badge/WinAPI-ReleaseCapture_SendMessage-blue">
  <img alt="Fallback" src="https://img.shields.io/badge/fallback-safe_noop-orange">
</p>

A borderless UserForm looks cleaner, but removing the native title bar also removes the normal Windows drag surface. The Date / Time Picker can restore practical movement by assigning drag behavior to a custom passive header surface.

---

## 🧭 Design policy

<p align="left">
  <img alt="Policy" src="https://img.shields.io/badge/policy-passive_surface_only-217346">
  <img alt="Controls" src="https://img.shields.io/badge/controls-do_not_intercept_clicks-orange">
</p>

Use only a passive surface as the drag area.

Recommended:

```text
Lbl_HeaderBanner      → drag surface
Lbl_HeaderMonth       → month picker action
Lbl_HeaderYear        → year picker action
Lbl_PrevMonth         → previous month action
Lbl_NextMonth         → next month action
Lbl_PrevYear          → previous year action
Lbl_NextYear          → next year action
Lbl_HeaderSettings    → settings action
```

Do not enable drag on active controls. This avoids accidental movement when the user intends to navigate or open a panel.

---

## 🧰 Helper responsibilities

<p align="left">
  <img alt="Module" src="https://img.shields.io/badge/module-M_DatePicker-6f42c1">
  <img alt="Form" src="https://img.shields.io/badge/form-UF_Form_BeginDrag-blue">
  <img alt="Hook" src="https://img.shields.io/badge/hook-MouseDown_router-orange">
</p>

The feature should be split across three layers:

```text
M_DatePicker
    M_Window_BeginUserFormDrag
        - resolves form window handle
        - calls ReleaseCapture
        - sends WM_NCLBUTTONDOWN / HTCAPTION

UF_DatePicker
    UF_Form_BeginDrag
        - public form method
        - delegates to M_Window_BeginUserFormDrag Me

cDatePickerLabelHook
    mLabel_MouseDown
        - checks DragEnabled
        - routes to UF_Form_BeginDrag
```

This keeps WinAPI implementation out of the form and out of the hook class.

---

## 🧪 Test matrix

<p align="left">
  <img alt="Tests" src="https://img.shields.io/badge/tests-drag_surface-217346">
  <img alt="Compatibility" src="https://img.shields.io/badge/compatibility-32%2F64_bit-blue">
</p>

Test the feature in these states:

| Scenario | Expected result |
|---|---|
| WinAPI available, borderless style on | header banner drags the form |
| WinAPI available, native title bar visible | native title bar can still drag; custom surface may also work |
| WinAPI unavailable | drag helper exits safely |
| Month/year label clicked | normal click action fires |
| Navigation arrow clicked | normal navigation action fires |
| Settings icon clicked | settings panel opens |
| Passive header banner dragged | form moves |

---

## 🛟 Troubleshooting

<p align="left">
  <img alt="Troubleshooting" src="https://img.shields.io/badge/troubleshooting-window_handle-orange">
</p>

If the form does not move:

- confirm the form caption is not blank
- confirm the caption is sufficiently unique while the form is open
- confirm `M_Platform_CanUseWinAPI` returns True
- confirm the drag-enabled label hook is stored in a live collection
- confirm the active surface is passive and receives MouseDown
- confirm `UF_Form_BeginDrag` is Public

---

## ✅ Drag checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-borderless_drag-brightgreen">
</p>

- ✅ `ReleaseCapture` and `SendMessage` are declared for 32-bit and 64-bit Office
- ✅ `M_Window_BeginUserFormDrag` is best-effort and Windows-only
- ✅ `UF_Form_BeginDrag` is Public
- ✅ only passive header surfaces are drag-enabled
- ✅ active controls keep normal click behavior
- ✅ Mac / unsupported platforms fail safely
