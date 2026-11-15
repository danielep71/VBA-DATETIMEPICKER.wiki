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

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted maintenance review — 2026-10-29:** the caption/window-lookup and
> integration-scope paragraphs below were checked against
> [`e4a3303`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/e4a3303479e4fbb8040bb680926df4620b311bd1).
> The earlier whole-page baseline above is retained; this is not a new release
> certification or a claim that every Wiki page is current.

> Every page records the release and the commit it was reviewed against. Where
> this wiki and the
> [repository documents](https://github.com/danielep71/VBA-DATETIMEPICKER)
> disagree, the repository is authoritative.

---

> 📅 A modern, reusable, worksheet-friendly **Date / Time Picker** for Excel VBA, designed around modeless interaction, in-grid activation, keyboard support, Ribbon callbacks, borderless drag support, settings persistence, and defensive workbook lifecycle cleanup.

---

## ✨ What this wiki covers

<p align="left">
  <img alt="Scope" src="https://img.shields.io/badge/Scope-Full_Project_Guidance-217346">
  <img alt="Audience" src="https://img.shields.io/badge/Audience-VBA_developers-blueviolet">
</p>

This wiki is the extended technical companion to the repository `README.md`. It documents how the Date / Time Picker is structured, installed, started, configured, maintained, tested, and safely embedded into real Excel workbooks.

> [!TIP]
> **Using the picker rather than building with it?** Read the
> [User Manual](https://github.com/danielep71/VBA-DATETIMEPICKER/blob/main/docs/USER_MANUAL.md). It explains, without VBA, how to open the
> picker, pick dates and times, what gets written where, the settings and
> troubleshooting. From `v1.2.3` each release also publishes it as a PDF.

The repository is intentionally more than a UserForm. It contains a small runtime framework composed of:

- 🧭 **`M_DatePicker.bas`** — public API, settings, write-back logic, context menu, keyboard shortcut, grid icon, timer, and WinAPI helpers
- 🧠 **`cDatePickerManager.cls`** — application-level event manager and workbook/worksheet context coordinator
- 🖼️ **`UF_DatePicker.frm`** — runtime-built modeless UserForm UI
- 🧷 **`cDatePickerLabelHook.cls`** — lightweight `WithEvents` router for runtime-created labels

Those four are the runtime framework. They are not by themselves a compilable
project: `M_DatePicker` reaches into `demo/M_DP_DEMO.bas` for the Ribbon demo
command, so the demo source is required at compile time too. See
[Installation and Import](Installation-and-Import) and
[#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86).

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

The project separates **user-facing captions** from **stable technical
identifiers**. They are different kinds of name and they change under different
rules.

### User-facing caption

```text
Date / Time Picker
```

Used in message-box titles and other visible text. The form caption also acts
as a native-window lookup key: `M_Window_GetUserFormHwnd` passes it to
`FindWindow` (`ThunderDFrame`, then `ThunderXFrame`). Keep `DP_FORM_CAPTION`
non-blank and distinctive among open UserForms; a blank caption prevents lookup,
and a duplicate can identify another window. Keep the four visible captions
aligned as described in [Customization and Theming](Customization-and-Theming).

### Repository name

```text
VBA-DATETIMEPICKER
```

The GitHub repository name used in project URLs. It is distinct from the stable
runtime identifiers below; changing display text does not require renaming them.

### Runtime identifiers

```text
VBA_DATETIMEPICKER
```

The underscore form is not an alternative spelling of the repository name. It is
the value of four identifiers the component uses to find its own state at
runtime:

| Identifier | Binds |
| --- | --- |
| `DP_SETTINGS_APP_NAME` | the registry application name every user's settings are stored under |
| `DP_CONTEXT_MENU_TAG` | the tag used to locate and remove the component's own context-menu controls |
| `DP_LEASE_BAR_NAME` | `__VBA_DATETIMEPICKER_RUNTIME_PROVIDER_LEASE__` |
| `DP_LEASE_MARKER_TAG` | `VBA_DATETIMEPICKER_RUNTIME_LEASE_OWNER` |

> [!CAUTION]
> Do not rename these to match the repository name or to improve display text.
> Each one is load-bearing for compatibility with copies already deployed:
>
> - **Settings** are read and written through `GetSetting` and `SaveSetting`
>   keyed on the application name. Rename it and every existing user silently
>   reverts to defaults — their preferences are still in the registry, under a
>   name nothing reads any more.
> - **Context-menu entries** registered by an older copy carry the old tag. A
>   renamed build cannot find them, so they are never removed.
> - **The provider lease** is a command bar that two copies can only share if
>   they agree on its name. Rename it and a new copy becomes invisible to an
>   older one; both then claim ownership of the Excel session. That is the
>   mixed-version hazard the `pre-v1.2.0` boundary describes, and renaming would
>   create a second one.
>
> The source comments call these "legacy" identifiers. They are retained because
> they are load-bearing, not because changing them was overlooked.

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

Use the sidebar for navigation.

---

## 🔌 Integration surface

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/Ribbon-Callbacks-217346">
  <img alt="Demo" src="https://img.shields.io/badge/Demo-Sheet_toggle-blue">
  <img alt="Drag" src="https://img.shields.io/badge/UserForm-Borderless_drag-6f42c1">
</p>

Beyond the picker itself, the component exposes:

- 🎛️ Ribbon buttons for **Show Picker**, **Reset** and **Demo**, bound to the
  `Ribbon_ShowPicker`, `Ribbon_Reset` and `Ribbon_Demo` callbacks
- ⌨️ A global launch shortcut, **Ctrl + Shift + D**
- 🪟 Optional borderless UserForm movement through a custom drag surface
- 📘 A demo sheet, very hidden on open and close, with a Ribbon toggle that
  builds it on first use — see [Demo Sheet Lifecycle](Demo-Sheet-Lifecycle)
- 💾 No demo-sheet hiding on save, so AutoSave workflows are not disrupted

The keyboard shortcut and context-menu registrations use application-wide Excel
state. The UserForm and demo worksheet are separate host UI objects; they are not
all application-wide registrations. The component coordinates shared state with
a one-provider lease and tears down through a single supported path. See
[Workbook Lifecycle](Workbook-Lifecycle) and [Architecture](Architecture).

---

## 🗒️ What changed in each release

Per-release wiki changes are recorded in [Update Notes](UPDATE_NOTES). Component
changes are in the repository
[`CHANGELOG.md`](https://github.com/danielep71/VBA-DATETIMEPICKER/blob/main/CHANGELOG.md).


