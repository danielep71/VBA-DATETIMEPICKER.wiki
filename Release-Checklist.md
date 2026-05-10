# 🚢 Release Checklist

<p align="left">
  <img alt="Release" src="https://img.shields.io/badge/release-GitHub_ready-217346">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-pre_publish-orange">
  <img alt="Quality" src="https://img.shields.io/badge/quality-production_minded-blue">
</p>

Use this checklist before publishing a new release or tagging a GitHub version.

---

## 🧾 Source files

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/area-source_files-217346">
  <img alt="Validation" src="https://img.shields.io/badge/validation-complete-blue">
</p>

- ✅ `M_DatePicker.bas` exported
- ✅ `cDatePickerManager.cls` exported
- ✅ `cDatePickerLabelHook.cls` exported
- ✅ `UF_DatePicker.frm` exported
- ✅ `UF_DatePicker.frx` included if referenced by the `.frm`
- ✅ no obsolete form/class/module names
- ✅ project compiles cleanly

---

## 🏷️ Naming

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/area-naming-217346">
  <img alt="User_Facing" src="https://img.shields.io/badge/caption-Date_%2F_Time_Picker-blue">
</p>

- ✅ user-facing caption is `Date / Time Picker`
- ✅ context menu caption is `Date / Time Picker`
- ✅ message-box title is `Date / Time Picker`
- ✅ registry app name remains `VBA_DATETIMEPICKER`
- ✅ command-bar tag remains `VBA_DATETIMEPICKER`
- ✅ technical names remain stable

---

## ⚙️ Settings

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/area-settings-6f42c1">
  <img alt="Persistence" src="https://img.shields.io/badge/persistence-tested-blue">
</p>

- ✅ settings load from defaults when missing
- ✅ settings save successfully
- ✅ settings panel reflects current values
- ✅ display settings refresh UI correctly
- ✅ structural settings unload/reopen as needed
- ✅ right-click/menu/keyboard/grid icon toggles apply side effects
- ✅ disabling grid icon removes stale icon

---

## 🔁 Lifecycle

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/area-lifecycle-orange">
  <img alt="Cleanup" src="https://img.shields.io/badge/cleanup-verified-blue">
</p>

- ✅ `Workbook_Open` starts runtime
- ✅ `BeforeSave` removes transient visual artifacts
- ✅ `BeforePrint` removes transient visual artifacts
- ✅ `BeforeClose` removes manager/menu/shortcut/timer/form/icons
- ✅ close-cancel recovery documented
- ✅ `DP_RepairRuntime` works after `Application.EnableEvents = False`

---

## 🖱️ Interaction

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/area-interaction-217346">
  <img alt="UX" src="https://img.shields.io/badge/UX-tested-blue">
</p>

- ✅ right-click opens picker
- ✅ grid icon opens picker
- ✅ keyboard shortcut opens picker
- ✅ modeless form remains usable while interacting with worksheet
- ✅ Today and Now write correct values
- ✅ close-after-selection true/false both work
- ✅ outside-month selection true/false both work

---

## 🧪 Regression scenarios

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/area-regression-brightgreen">
  <img alt="Cases" src="https://img.shields.io/badge/cases-edge_dates-orange">
</p>

Test:

```text
month end
year end
leap day
outside-month days
blank date-formatted cells
cells containing actual dates
cells containing non-date values
protected / unusual sheets if relevant
normal and compact layout
WinAPI enabled and disabled
```

---

## 📚 Documentation

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/area-documentation-217346">
  <img alt="README" src="https://img.shields.io/badge/README-updated-blue">
  <img alt="Wiki" src="https://img.shields.io/badge/Wiki-updated-6f42c1">
</p>

- ✅ README updated
- ✅ screenshots paths valid
- ✅ wiki pages updated
- ✅ public API docs match source code
- ✅ lifecycle examples match current module API
- ✅ release notes mention breaking changes or migration steps

---

## 🧹 Final cleanup before committing

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/area-final_cleanup-orange">
  <img alt="Commit" src="https://img.shields.io/badge/commit-clean-brightgreen">
</p>

Run:

```vb
DP_Close
M_Timer_Stop
M_ContextMenu_Remove
M_KeyboardShortcut_Remove
M_GridIcon_PurgeAll
```

Then export source files, commit, and tag.
