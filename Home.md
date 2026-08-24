# VBA-DATETIMEPICKER Wiki

<p align="left">
  <img alt="Component" src="https://img.shields.io/badge/Component-Date_%2F_Time_Picker-217346">
  <img alt="Platform" src="https://img.shields.io/badge/Platform-Excel_VBA-blue">
  <img alt="UI" src="https://img.shields.io/badge/UI-Modeless_UserForm-00A3E0">
  <img alt="Ribbon" src="https://img.shields.io/badge/Ribbon-Callback_Ready-217346">
  <img alt="Add-in" src="https://img.shields.io/badge/Add--in-.xlam_available-6f42c1">
  <img alt="Shortcut" src="https://img.shields.io/badge/Ctrl_%2B_Shift_%2B_D-Supported-green">
  <img alt="Drag" src="https://img.shields.io/badge/Borderless_Drag-Supported-green">
  <img alt="Architecture" src="https://img.shields.io/badge/Architecture-Manager_driven-6f42c1">
  <img alt="Status" src="https://img.shields.io/badge/Wiki-GitHub_Ready-orange">
</p>

> **Applies to:** `v1.2.0` &nbsp;·&nbsp; **Reviewed commit:** [`6435c91`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/6435c9170f1707a6269f2e307d158a0faf0cae21)

> ### ⚠️ Partially verified against v1.2.0
>
> Navigation, file paths, the public API surface, and the write-back,
> window-style, keyboard-shortcut and settings-namespace behavior have been
> checked against `v1.2.0` source.
>
> Two areas are deliberately **not** yet updated, because the behavior they
> describe is still being decided:
>
> - **Registry and settings scope** — see
>   [#26](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/26).
> - **Running more than one DatePicker copy in one Excel session** — see
>   [#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37).
>
> Every page records the commit it was reviewed against. The final
> source-to-wiki verification pass is tracked in
> [#17](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/17).

---

> 📅 A modern, reusable, worksheet-friendly **Date / Time Picker** for Excel VBA, designed around modeless interaction, in-grid activation, keyboard support, Ribbon callbacks, borderless drag support, settings persistence, and defensive workbook lifecycle cleanup.

---

## ✨ What this wiki covers

<p align="left">
  <img alt="Scope" src="https://img.shields.io/badge/Scope-Full_Project_Guidance-217346">
  <img alt="Audience" src="https://img.shields.io/badge/Audience-VBA_developers-blueviolet">
</p>

This wiki is the extended technical companion to the repository `README.md`. It documents how the Date / Time Picker is structured, installed, started, configured, maintained, tested, and safely embedded into real Excel workbooks.

The repository is intentionally more than a UserForm. It contains a small runtime framework composed of:

- 🧭 **`M_DatePicker.bas`** — public API, settings, write-back logic, context menu, keyboard shortcut, grid icon, timer, and WinAPI helpers
- 🧠 **`cDatePickerManager.cls`** — application-level event manager and workbook/worksheet context coordinator
- 🖼️ **`UF_DatePicker.frm`** — runtime-built modeless UserForm UI
- 🧷 **`cDatePickerLabelHook.cls`** — lightweight `WithEvents` router for runtime-created labels

---

## 🗺️ Recommended reading path

<p align="left">
  <img alt="Path" src="https://img.shields.io/badge/Path-New_users_to_maintainers-blue">
  <img alt="Depth" src="https://img.shields.io/badge/Depth-Progressive-brightgreen">
</p>

For a first pass, read the pages in this order:

1. 🚀 **Getting Started** — import files, start the manager, open the picker
2. 🔁 **Workbook Lifecycle** — what to write in `Workbook_Open`, `BeforeClose`, `BeforeSave`, and `BeforePrint`
3. 🧩 **Public API** — the public macros, settings routines, and cleanup methods you will call most often
4. 🏗️ **Architecture** — how the manager, module, form, and hooks work together
5. ⚙️ **Settings and Configuration** — persisted settings, runtime setters/getters, and integration toggles
6. 🧪 **Testing and Demo Guide** — practical checks before publishing or embedding the component
7. 🛟 **Troubleshooting** — common symptoms, likely causes, and repair commands

---

## 🧭 Naming convention

<p align="left">
  <img alt="Naming" src="https://img.shields.io/badge/Naming-Stable_identifiers-lightgrey">
  <img alt="User_Facing" src="https://img.shields.io/badge/Caption-Date_%2F_Time_Picker-217346">
  <img alt="Compatibility" src="https://img.shields.io/badge/Compatibility-VBA_DATETIMEPICKER-blue">
</p>

The preferred user-facing name is:

```text
Date / Time Picker
```

The internal repository/project identity remains:

```text
VBA-DATETIMEPICKER
VBA_DATETIMEPICKER
```

Do not rename registry keys, command-bar tags, module names, class names, or public macros merely to improve display text. The project intentionally separates **user-facing captions** from **stable technical identifiers**.

---

## 🧱 Core design principles

<p align="left">
  <img alt="Design" src="https://img.shields.io/badge/Design-Excel_first-217346">
  <img alt="Safety" src="https://img.shields.io/badge/Safety-Defensive_cleanup-blue">
  <img alt="Maintainability" src="https://img.shields.io/badge/Maintainability-Modular-6f42c1">
</p>

- 📌 **Modeless by default** — the user can keep working in Excel while the picker remains open
- 🧠 **Manager-driven integration** — Excel events are owned by a dedicated manager class
- 🧩 **Runtime UI composition** — the form builds and reuses its controls at runtime
- 🧹 **Hard-boundary cleanup** — save, print, close, deactivate, and teardown paths, clear transient UI
- ⚙️ **Persisted settings** — user preferences are stored through VBA registry persistence
- ⌨️ **Mouse + keyboard workflow** — the component supports both point-and-click and keyboard users
- 🛡️ **Enterprise-friendly VBA** — explicit error policies, reentrancy guards, and defensive cleanup are central

---

## 📚 Wiki pages

<p align="left">
  <img alt="Pages" src="https://img.shields.io/badge/Pages-Complete_set-orange">
  <img alt="Usage" src="https://img.shields.io/badge/Usage-GitHub_Wiki-blue">
</p>

Use the sidebar for navigation. If you are publishing these files to GitHub Wiki, copy each `.md` file into the wiki repository using the same filename.


## 🆕 Recent integration additions

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/New-Ribbon_callbacks-217346">
  <img alt="Demo" src="https://img.shields.io/badge/New-Demo_sheet_toggle-blue">
  <img alt="Drag" src="https://img.shields.io/badge/New-Borderless_drag-6f42c1">
</p>

This wiki version reflects the latest integration model:

- 🎛️ Ribbon callbacks for **Show Picker**, **Repair Runtime**, and **Demo**
- ⌨️ Global launch shortcut through **Ctrl + Shift + D**
- 🪟 Optional borderless UserForm movement through a custom drag surface
- 📘 Demo-sheet lifecycle using **VeryHidden on open / close** and a **Ribbon toggle** for showing or hiding the demo sheet
- 💾 No demo-sheet hiding on save, to avoid disrupting AutoSave workflows


