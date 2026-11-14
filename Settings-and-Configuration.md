# ⚙️ Settings and Configuration

<p align="left">
  <img alt="Settings" src="https://img.shields.io/badge/settings-registry_backed-217346">
  <img alt="UI" src="https://img.shields.io/badge/UI-in_form_panel-6f42c1">
  <img alt="Persistence" src="https://img.shields.io/badge/persistence-SaveSetting_GetSetting-blue">
  <img alt="Shortcut" src="https://img.shields.io/badge/default_shortcut-Ctrl_%2B_Shift_%2B_D-orange">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

The Date / Time Picker stores user preferences through standard VBA registry persistence. Settings are loaded into public module-level state, used by the manager and form, and persisted by explicit settings actions.

---

## 🗃️ Registry location

<p align="left">
  <img alt="Storage" src="https://img.shields.io/badge/storage-HKCU-217346">
  <img alt="Key" src="https://img.shields.io/badge/key-VBA_DATETIMEPICKER-blue">
</p>

Settings are stored under the standard VBA application settings path:

```text
HKCU\Software\VB and VBA Program Settings\VBA_DATETIMEPICKER
```

The legacy application name is intentionally stable:

```vb
DP_SETTINGS_APP_NAME = "VBA_DATETIMEPICKER"
```

Do not rename this constant. It is the default application name and changing it
would orphan every existing user's settings.

### Persistence is scoped to the Windows user

By default **every** DatePicker deployment under one Windows account reads and
writes that single location. Two workbooks that never run at the same time can
still change each other's saved preferences, because loading settings normalizes
and re-saves them — so merely reading rewrites the shared location.

Some of what is stored is a reasonable user-wide preference: first day of week,
local names, weekend highlighting. Some describes one deployment: the right-click
entry, the in-grid icon, the keyboard shortcut, WinAPI styling, and the holiday
callback name, which the picker later executes through `Application.Run`.

### Isolating one deployment

Configure a namespace **before anything loads settings**, which includes ordinary
`DP_Start`:

```vb
M_Settings_SetNamespace "TreasuryTool"
```

That deployment then persists under:

```text
HKCU\Software\VB and VBA Program Settings\VBA_DATETIMEPICKER__TreasuryTool
```

```text
no namespace configured   VBA_DATETIMEPICKER            unchanged from earlier releases
namespace "TreasuryTool"  VBA_DATETIMEPICKER__TreasuryTool
```

Four points worth knowing:

- **The default is unchanged.** Configure nothing and the add-in reads and writes
  exactly where it always did.
- **The namespace locks once settings load.** Changing it afterwards is refused,
  because values read from one namespace would then be written into another.
- **A new namespace starts from defaults.** Nothing is copied from the shared
  location — importing it would carry across the very settings the namespace
  exists to separate, the holiday callback included.
- **You choose the namespace.** It is never derived from the workbook name or
  path, which change on rename, move or copy and would make settings appear to
  vanish. The release version is not used either, which would make every upgrade
  look like a reset.

`M_Settings_GetNamespace` returns the configured value; an empty string means the
legacy shared scope.

> [!NOTE]
> A settings namespace is **persistent** and deliberately survives Excel. The
> one-provider lease is **runtime** state that dies with the process. They are
> different identities with different lifetimes, and neither is used as the
> other.

---

## 🧭 Settings sections

<p align="left">
  <img alt="Sections" src="https://img.shields.io/badge/sections-Display_Behavior_Features_Advanced-6f42c1">
  <img alt="Compatibility" src="https://img.shields.io/badge/compatibility-stable_keys-blue">
</p>

Settings are stored in four registry sections under the effective application
name:

```text
Display    FirstDayOfWeek, UseLocalNames, HighlightWeekends
Behavior   AllowOutsideMonth, CloseAfterSelection, ClockMode, SizeMode
Features   ShowRightClick, ShowGridIcon, EnableKeyboardShortcut
Advanced   UseWinAPI, HolidayCallback
```

The four `Behavior` values are always written there. When one is missing from
`Behavior`, the loader falls back to the legacy `Display` location before using
the default.

The groups below follow the settings panel's **Display**, **Behavior** and
**Integration** tabs, not the registry sections. The Display tab carries the live
clock and compact layout checkboxes, whose values (`ClockMode`, `SizeMode`) are
stored under `Behavior`; Integration values are stored under `Features` and
`Advanced`. The keyboard shortcut and the holiday callback have no panel control.

---

## 🖼️ Display settings

<p align="left">
  <img alt="Group" src="https://img.shields.io/badge/group-display-217346">
  <img alt="Captions" src="https://img.shields.io/badge/captions-local_or_fixed-blue">
  <img alt="Layout" src="https://img.shields.io/badge/layout-normal_or_compact-orange">
</p>

Display settings control what the user sees:

- 📆 **First day of week** — Sunday or Monday
- 🌐 **Use local names** — local month/day captions or fixed English captions
- 🕒 **Clock mode** — static or live footer clock
- 📐 **Size mode** — normal or compact layout
- 🎯 **Highlight weekends** — bold/visual weekend treatment

Important routines:

```vb
M_Settings_SetFirstDayOfWeek vbMonday
M_Settings_SetUseLocalNames True
M_Settings_SetClockMode DP_ClockMode_Live
M_Settings_SetSizeMode DP_SizeMode_Compact
M_Settings_SetHighlightWeekends True
```

---

## 🧭 Behavior settings

<p align="left">
  <img alt="Group" src="https://img.shields.io/badge/group-behavior-217346">
  <img alt="Selection" src="https://img.shields.io/badge/selection-outside_month-blue">
  <img alt="Close" src="https://img.shields.io/badge/close_after_selection-configurable-orange">
</p>

Behavior settings control how selection works:

- 📅 **Allow outside-month selection** — whether leading/trailing grid days from adjacent months are selectable
- 🚪 **Close after selection** — whether the modeless form closes after a successful write-back

Important routines:

```vb
M_Settings_SetAllowOutsideMonthSelection True
M_Settings_SetCloseAfterSelection True
```

---

## 🔌 Integration settings

<p align="left">
  <img alt="Group" src="https://img.shields.io/badge/group-integration-217346">
  <img alt="Entry_Points" src="https://img.shields.io/badge/entry_points-right_click_grid_icon_keyboard-blue">
  <img alt="WinAPI" src="https://img.shields.io/badge/WinAPI-optional-orange">
</p>

Integration settings control how the picker is launched and styled:

- 🖱️ **Right-click menu** — adds/removes context-menu launch entry
- 📌 **In-grid icon** — shows a contextual worksheet icon near eligible cells
- ⌨️ **Keyboard shortcut** — `Ctrl + Shift + D`, on by default; no panel checkbox, set in code
- 🪟 **WinAPI styling** — optional Windows-specific title-bar styling

Important routines:

```vb
M_Settings_SetShowRightClick True
M_Settings_SetShowGridIcon True
M_Settings_SetEnableKeyboardShortcut True
M_Settings_SetUseWinAPI True
```

The settings panel no longer protects users from disabling every interactive
entry point, because doing so meant taking a session-wide key binding on their
behalf. Disabling all three is a permitted configuration; the picker is then
opened through `DP_Show`, `Ribbon_ShowPicker`, or a caller-supplied button.

---

## 🗓️ Holiday callback

<p align="left">
  <img alt="Feature" src="https://img.shields.io/badge/feature-holiday_callback-blue">
  <img alt="Status" src="https://img.shields.io/badge/status-optional-orange">
</p>

The module supports an optional holiday callback name:

```vb
M_Settings_SetHolidayCallback "MyHolidayFunction"
```

A callback can be used by date policy logic to treat certain dates as holidays. Keep the callback function deterministic and lightweight.

Example shape:

```vb
Public Function MyHolidayFunction(ByVal CandidateDate As Date) As Boolean

    MyHolidayFunction = False

End Function
```

---

## 🧯 Settings repair and defaults

<p align="left">
  <img alt="Defaults" src="https://img.shields.io/badge/defaults-available-217346">
  <img alt="Repair" src="https://img.shields.io/badge/repair-safe_load-blue">
</p>

The settings loader should tolerate missing or malformed values by falling back to defaults.

Defaults include:

```text
First day of week       Monday
Use local names         True
Allow outside month     True
Highlight weekends      True
Close after selection   True
Show right-click menu   True
Show in-grid icon       True
Keyboard shortcut       True
Holiday callback        none
```

`ClockMode`, `SizeMode` and `UseWinAPI` fall back to the module's own defaults in
the same way. `UseWinAPI` is additionally normalized against what the platform
can actually do, so a stored `True` on a host without the required API resolves
to disabled rather than failing at use.

To re-read persisted settings into module state:

```vb
M_Settings_Load
```

> [!IMPORTANT]
> `DP_RepairRuntime` does **not** repair settings. It rebuilds the runtime —
> manager, menu, shortcut, icons — and touches persisted values only insofar as
> `M_Settings_EnsureLoaded` loads them if nothing has yet.
>
> It is also the wrong call immediately after an import: a module re-import
> destroys the token proving provider ownership while the lease survives in the
> Excel process, and `DP_RepairRuntime` refuses a caller that cannot prove
> ownership. That case needs `DP_ForceReleaseProviderLease` followed by
> `DP_Start`, or an Excel restart.
>
> There is no routine that resets persisted settings to defaults. Defaults apply
> only where a stored value is missing or unparseable. To start clean, delete the
> registry key for the effective application name, or configure a new namespace —
> a new namespace starts from defaults by design.

---

## ✅ Configuration checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-settings-brightgreen">
  <img alt="Persistence" src="https://img.shields.io/badge/persistence-confirmed-blue">
</p>

- ✅ settings load before manager startup
- ✅ settings save through explicit Save action or setter routines
- ✅ right-click menu updates after changing right-click setting
- ✅ keyboard shortcut updates after changing keyboard setting
- ✅ grid icon is removed when the feature is disabled
- ✅ compact layout rebuilds the form after save
- ✅ WinAPI styling changes apply after reopen when needed


---

## ⌨️ Keyboard shortcut setting

<p align="left">
  <img alt="Shortcut" src="https://img.shields.io/badge/shortcut-Ctrl_%2B_Shift_%2B_D-217346">
  <img alt="Default" src="https://img.shields.io/badge/binding-on_by_default-blue">
</p>

The default global launch shortcut is:

```text
Ctrl + Shift + D
```

The shortcut is bound when the setting is enabled, which is the default.
Disabling the right-click entry and the in-grid icon has no effect on it.

```text
keyboard enabled (default)    the DatePicker binds Ctrl + Shift + D
keyboard disabled             it never binds, whatever else is disabled
```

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

An earlier release forced the setting on when both other access paths were
disabled, to avoid a configuration with no entry point. `Application.OnKey` is a
session-wide binding, so that rule took the key — possibly from another add-in —
on behalf of a user who had turned the shortcut off.

Zero built-in interactive access paths is now a permitted configuration. The
picker is then opened through `DP_Show`, `Ribbon_ShowPicker`, or a caller-supplied
button.

> [!NOTE]
> Excel exposes no way to read the current `Application.OnKey` assignment.
> Enabling the shortcut may silently replace a binding another workbook or add-in
> made, and disabling it restores Excel's **default** handling rather than what
> was displaced.

Ribbon callbacks are not a persisted setting in the same sense. They are available when the workbook or add-in includes matching RibbonX `customUI.xml`.

---

## 🎛️ Ribbon and demo visibility policy

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/Ribbon-callback_based-217346">
  <img alt="Demo" src="https://img.shields.io/badge/demo-VeryHidden_on_open_close-orange">
</p>

Ribbon integration is controlled by the workbook/add-in package rather than registry settings.

Recommended demo visibility policy:

```text
Workbook_Open        → hide demo sheet very hidden
Ribbon_Demo          → build on first use, then toggle
Workbook_BeforeClose → hide demo sheet very hidden
Workbook_BeforeSave  → do not hide demo sheet when AutoSave is used
```

This avoids disrupting users during AutoSave while still keeping the demo sheet out of the normal workbook surface.
