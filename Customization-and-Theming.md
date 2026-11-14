# 🎨 Customization and Theming

<p align="left">
  <img alt="Customization" src="https://img.shields.io/badge/customization-colors_layout_behavior-217346">
  <img alt="Theme" src="https://img.shields.io/badge/theme-constant_driven-blue">
  <img alt="Safety" src="https://img.shields.io/badge/safety-compile_after_changes-orange">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

The Date / Time Picker is designed to be customized through constants and settings rather than scattered magic numbers.

---

## 🎨 User-facing caption

<p align="left">
  <img alt="Naming" src="https://img.shields.io/badge/naming-user_facing-217346">
  <img alt="Caption" src="https://img.shields.io/badge/caption-Date_%2F_Time_Picker-blue">
</p>

The intended user-facing caption is:

```text
Date / Time Picker
```

> [!IMPORTANT]
> Since `v1.2.3` every surface uses it ([#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88)):
>
> ```text
> DP_FORM_CAPTION           "Date / Time Picker"   form title bar
> customUI.xml              "Date / Time Picker"   Ribbon group
> DP_MSGBOX_TITLE           "Date / Time Picker"   message boxes
> DP_CONTEXT_MENU_CAPTION   "Date / Time Picker"   right-click entry
> ```
>
> To rename the component, change all four together. The regression pack
> asserts the form caption and every right-click entry against
> `DP_MSGBOX_TITLE`, so a partial change fails the run.
>
> `DP_FORM_CAPTION` carries an extra constraint: the window handle is resolved
> by `FindWindow("ThunderDFrame", <form caption>)`, so it must stay non-blank and
> distinctive enough to identify the form while it is open, or borderless drag
> resolves the wrong window.

Names that must not change, and why they differ:

```text
VBA_DATETIMEPICKER      registry application name, context-menu tag and lease
                        bar; renaming orphans settings, strands menu entries and
                        splits the provider-lease protocol
Ribbon_ShowPicker       bound by name from customUI.xml onAction attributes
Ribbon_Reset
Ribbon_Demo
DP_Show                 supported API that host code calls
DP_Click                public callback the context menu and grid icon are
                        bound to by name; not in the primary consumer API,
                        classification open under #25
M_DatePicker            module and form names that imports and qualified macro
UF_DatePicker           names depend on
```

`VBA-DATETIMEPICKER`, with the hyphen, is only the GitHub repository name. It
appears nowhere in the source, so nothing at runtime depends on it — see
[[Home]].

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

---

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
