# ⚙️ Settings and Configuration

<p align="left">
  <img alt="Settings" src="https://img.shields.io/badge/settings-registry_backed-217346">
  <img alt="UI" src="https://img.shields.io/badge/UI-in_form_panel-6f42c1">
  <img alt="Persistence" src="https://img.shields.io/badge/persistence-SaveSetting_GetSetting-blue">
</p>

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

Do not rename this key unless you intentionally want to reset or migrate persisted user settings.

---

## 🧭 Settings sections

<p align="left">
  <img alt="Sections" src="https://img.shields.io/badge/sections-Display_Behavior_Features_Advanced-6f42c1">
  <img alt="Compatibility" src="https://img.shields.io/badge/compatibility-stable_keys-blue">
</p>

Settings are grouped conceptually into areas such as:

```text
Display
Behavior
Features
Advanced
```

Typical keys include:

```text
FirstDayOfWeek
UseLocalNames
AllowOutsideMonth
HighlightWeekends
CloseAfterSelection
ClockMode
SizeMode
ShowRightClick
ShowGridIcon
EnableKeyboardShortcut
UseWinAPI
HolidayCallback
```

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
- ⌨️ **Keyboard shortcut** — `Ctrl + Shift + D`
- 🪟 **WinAPI styling** — optional Windows-specific title-bar styling

Important routines:

```vb
M_Settings_SetShowRightClick True
M_Settings_SetShowGridIcon True
M_Settings_SetEnableKeyboardShortcut True
M_Settings_SetUseWinAPI True
```

The settings panel protects users from disabling every visible/manual entry point. If right-click and in-grid icon are disabled, the keyboard shortcut fallback should remain enabled.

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
```

Run this after import or if settings become inconsistent:

```vb
DP_RepairRuntime
```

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
