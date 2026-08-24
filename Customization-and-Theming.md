# 🎨 Customization and Theming

<p align="left">
  <img alt="Customization" src="https://img.shields.io/badge/customization-colors_layout_behavior-217346">
  <img alt="Theme" src="https://img.shields.io/badge/theme-constant_driven-blue">
  <img alt="Safety" src="https://img.shields.io/badge/safety-compile_after_changes-orange">
</p>

> **Applies to:** `v1.2.0` &nbsp;·&nbsp; **Reviewed commit:** [`6435c91`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/6435c9170f1707a6269f2e307d158a0faf0cae21)

The Date / Time Picker is designed to be customized through constants and settings rather than scattered magic numbers.

---

## 🎨 User-facing caption

<p align="left">
  <img alt="Naming" src="https://img.shields.io/badge/naming-user_facing-217346">
  <img alt="Caption" src="https://img.shields.io/badge/caption-Date_%2F_Time_Picker-blue">
</p>

Use this user-facing caption consistently:

```text
Date / Time Picker
```

Keep stable technical identifiers unchanged:

```text
VBA-DATETIMEPICKER
VBA_DATETIMEPICKER
Ribbon_ShowPicker / Ribbon_Reset / Ribbon_Demo
UF_DatePicker
M_DatePicker
DP_Show
DP_Click
```

---

## 🌈 Theme constants

<p align="left">
  <img alt="Theme" src="https://img.shields.io/badge/theme-colors-217346">
  <img alt="Location" src="https://img.shields.io/badge/location-module_and_form_constants-6f42c1">
</p>

Theme values exist both in the public/shared module and the UserForm-specific layout constants.

Typical theme concepts:

```text
Header background
Header foreground
Form background
Primary text
Muted text
Light border
Hover background
Footer background
Selected date background
Selected date foreground
Today background
Holiday foreground
```

When customizing, prefer changing named constants rather than editing individual formatting blocks.

---

## 📐 Layout constants

<p align="left">
  <img alt="Layout" src="https://img.shields.io/badge/layout-constant_driven-217346">
  <img alt="Grid" src="https://img.shields.io/badge/grid-6x7-blue">
</p>

The UserForm layout is controlled through constants for:

- form size
- native-title-bar compensation
- header positions
- day grid spacing
- picker panel size
- settings panel size
- footer group positions
- compact settings icon

After changing layout constants, run a visual smoke test in both normal and compact mode.

---

## 🪟 WinAPI styling

<p align="left">
  <img alt="WinAPI" src="https://img.shields.io/badge/WinAPI-optional-orange">
  <img alt="Styling" src="https://img.shields.io/badge/styling-title_bar_removal-blue">
</p>

WinAPI-related behavior should be split conceptually:

```text
M_Platform_CanUseWinAPI       → platform capability
M_Platform_ShouldUseWinAPI    → capability + user setting for optional styling
```

Recommended rule:

```text
Title-bar removal      → use M_Platform_ShouldUseWinAPI
Mouse positioning      → use M_Platform_CanUseWinAPI
```

This means disabling optional WinAPI styling does not necessarily disable useful Windows-based positioning.

---

## 🧩 Settings panel customization

<p align="left">
  <img alt="Settings_UI" src="https://img.shields.io/badge/settings_UI-MultiPage-6f42c1">
  <img alt="Tabs" src="https://img.shields.io/badge/tabs-label_based-217346">
</p>

The settings panel uses a hidden native MultiPage tab strip and a label-based fake tab strip. This allows custom visual styling while keeping MultiPage page organization.

Pages:

```text
Display
Behavior
Integration
```

If you add a setting, update all of these areas:

1. constants / setting key
2. default value
3. load/save logic
4. setter/getter if needed
5. settings panel build
6. settings panel refresh
7. settings panel save
8. README/wiki documentation
9. demo/regression checklist

---
---

## 🪟 Borderless drag surface customization

<p align="left">
  <img alt="Drag" src="https://img.shields.io/badge/customization-drag_surface-217346">
  <img alt="Rule" src="https://img.shields.io/badge/rule-passive_labels_only-orange">
</p>

If you enable borderless styling, keep drag behavior on a passive surface such as the header banner.

Recommended:

```text
Lbl_HeaderBanner      → draggable
Lbl_HeaderMonth       → not draggable
Lbl_HeaderYear        → not draggable
Navigation arrows     → not draggable
Settings icons        → not draggable
```

This keeps the form movable while preserving normal click behavior for active controls.



## ✅ Customization checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-customization-brightgreen">
  <img alt="Regression" src="https://img.shields.io/badge/regression-required-orange">
</p>

- ✅ change named constants, not scattered values
- ✅ compile after every layout or settings change
- ✅ test normal and compact layout
- ✅ test WinAPI enabled and disabled
- ✅ test local names enabled and disabled
- ✅ test Sunday and Monday first-day modes
- ✅ test workbook save/print/close cleanup after visual changes
