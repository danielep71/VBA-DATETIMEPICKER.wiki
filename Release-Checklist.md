# 🚢 Release Checklist

<p align="left">
  <img alt="Release" src="https://img.shields.io/badge/Release-GitHub_ready-217346">
  <img alt="Checklist" src="https://img.shields.io/badge/Checklist-Pre_publish-orange">
  <img alt="Quality" src="https://img.shields.io/badge/Quality-Production_minded-blue">
</p>

> **Applies to:** `v1.2.0` &nbsp;·&nbsp; **Reviewed commit:** [`6435c91`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/6435c9170f1707a6269f2e307d158a0faf0cae21)

Use this checklist before publishing a new release or tagging a GitHub version.

---

## 🧾 Source files

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/Area-Source_files-217346">
  <img alt="Validation" src="https://img.shields.io/badge/Validation-Complete-blue">
</p>

- ✅ `M_DatePicker.bas` exported
- ✅ `cDatePickerManager.cls` exported
- ✅ `cDatePickerLabelHook.cls` exported
- ✅ `UF_DatePicker.frm` exported
- ✅ `UF_DatePicker.frx` included if referenced by the `.frm`
- ✅ No obsolete form/class/module names
- ✅ Project compiles cleanly
- ✅ Ribbon callbacks compile if RibbonX support is included
- ✅ Borderless drag helper compiles on 32-bit and 64-bit Office

---

## 🏷️ Naming

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/Area-Naming-217346">
  <img alt="User_Facing" src="https://img.shields.io/badge/Caption-Date_%2F_Time_Picker-blue">
</p>

- ✅ User-facing caption is `Date / Time Picker`
- ✅ Context menu caption is `Date / Time Picker`
- ✅ Message-box title is `Date / Time Picker`
- ✅ Registry app name remains `VBA_DATETIMEPICKER`
- ✅ Command-bar tag remains `VBA_DATETIMEPICKER`
- ✅ Technical names remain stable

---

## ⚙️ Settings

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/Area-Settings-6f42c1">
  <img alt="Persistence" src="https://img.shields.io/badge/Persistence-Tested-blue">
</p>

- ✅ Settings loaded from defaults when missing
- ✅ Settings saved successfully
- ✅ Settings panel reflects current values
- ✅ Display settings refresh UI correctly
- ✅ Structural settings unload/reopen as needed
- ✅ Right-click/menu/keyboard/grid icon toggles apply side effects
- ✅ Disabling the grid icon removes the stale icon

---

## 🔁 Lifecycle

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/Area-Lifecycle-orange">
  <img alt="Cleanup" src="https://img.shields.io/badge/Cleanup-Verified-blue">
</p>

- ✅ `Workbook_Open` starts runtime
- ✅ `BeforeSave` removes transient visual artifacts
- ✅ `BeforePrint` removes transient visual artifacts
- ✅ `BeforeClose` removes manager/menu/shortcut/timer/form/icons
- ✅ Close-cancel recovery documented
- ✅ `DP_RepairRuntime` works after `Application.EnableEvents = False`

---

## 🖱️ Interaction

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/Area-Interaction-217346">
  <img alt="UX" src="https://img.shields.io/badge/UX-Tested-blue">
</p>

- ✅ Right-click opens picker
- ✅ Grid icon opens picker
- ✅ Keyboard shortcut opens picker
- ✅ Modeless form remains usable while interacting with the worksheet
- ✅ Today and Now write correct values
- ✅ Close-after-selection true/false both work
- ✅ Outside-month selection true/false both work

---

## 🧪 Regression scenarios

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/Area-Regression-brightgreen">
  <img alt="Cases" src="https://img.shields.io/badge/Cases-Edge_dates-orange">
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
  <img alt="Area" src="https://img.shields.io/badge/Area-Documentation-217346">
  <img alt="README" src="https://img.shields.io/badge/README-Updated-blue">
  <img alt="Wiki" src="https://img.shields.io/badge/Wiki-Updated-6f42c1">
</p>

- ✅ README updated
- ✅ Screenshots paths valid
- ✅ Wiki pages updated
- ✅ Public API docs match source code
- ✅ lifecycle examples match current module API
- ✅ Release notes mention breaking changes or migration steps
- ✅ When the public API changes, `Public-API.md` and the README API table are updated together
- ✅ When the install method or UI internals change, `Installation-and-Import.md` and `UserForm-UI-Layer.md` are updated
- ✅ `UPDATE_NOTES.md` records the documentation changes for this version

---

## 🧹 Final cleanup before committing

<p align="left">
  <img alt="Area" src="https://img.shields.io/badge/Area-Final_cleanup-orange">
  <img alt="Commit" src="https://img.shields.io/badge/Commit-Clean-brightgreen">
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


---

## 📦 Build and publish artifacts

<p align="left">
  <img alt="Artifact" src="https://img.shields.io/badge/Artifact-.xlam-6f42c1">
  <img alt="Publish" src="https://img.shields.io/badge/Publish-Release_asset-217346">
  <img alt="Repo" src="https://img.shields.io/badge/Repo-Binary_free-blue">
</p>

The `.xlam` is a binary build artifact and must stay out of source control — it ships only as a release asset.

- ✅ `DATETIMEPICKER.xlam` rebuilt from the current source
- ✅ Add-in opens, enables, and runs from the Excel Add-ins manager
- ✅ `.gitignore` excludes `/dist/*.xlam` and the binary is **not** tracked (`git status` clean)
- ✅ `dist/README.md` points users to the Releases page
- ✅ GitHub Release created and tagged (for example `v1.1.0`)
- ✅ `DATETIMEPICKER.xlam` attached to the Release as a downloadable asset
- ✅ Release notes pasted into the Release body

---

## 🎛️ Ribbon, shortcut, drag, and demo lifecycle

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/Release-Ribbon_checked-217346">
  <img alt="Shortcut" src="https://img.shields.io/badge/Release-Ctrl_%2B_Shift_%2B_D_checked-blue">
  <img alt="Demo" src="https://img.shields.io/badge/Release-Demo_toggle_checked-orange">
</p>

Before publishing a release:

- ✅ `Ribbon_ShowPicker` opens or refreshes the picker
- ✅ `Ribbon_Reset` runs `DP_RepairRuntime` and displays a success message
- ✅ `Ribbon_Demo` shows the demo sheet when hidden
- ✅ `Ribbon_Demo` hides the demo sheet when visible
- ✅ `Ctrl + Shift + D` opens or refreshes the picker
- ✅ Borderless form drag works from the passive header surface
- ✅ Active header controls remain clickable and do not accidentally drag
- ✅ Demo sheet is `xlSheetVeryHidden` on workbook open
- ✅ Demo sheet is `xlSheetVeryHidden` before workbook close
- ✅ Demo sheet is **not** forcibly hidden during save when AutoSave is used
