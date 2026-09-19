# 📘 Demo Sheet Lifecycle

<p align="left">
  <img alt="Demo" src="https://img.shields.io/badge/Demo_sheet-DATE_PICKER_DEMO-217346">
  <img alt="Visibility" src="https://img.shields.io/badge/Visibility-xlSheetVeryHidden-orange">
  <img alt="AutoSave" src="https://img.shields.io/badge/AutoSave-Do_not_hide_on_save-blue">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

The demo worksheet is useful for showcasing the Date / Time Picker, but it should not remain visible during normal workbook use.

---

## 🧭 Visibility policy

<p align="left">
  <img alt="Policy" src="https://img.shields.io/badge/Policy-Open_Close_Toggle-217346">
  <img alt="Save" src="https://img.shields.io/badge/Save-No_demo_hiding-orange">
</p>

Recommended behavior:

```text
Workbook_Open        → hide demo sheet very hidden
Ribbon_Demo          → if absent, build it, then show and activate it
Ribbon_Demo          → if hidden, show and activate it
Ribbon_Demo          → if visible, hide it very hidden
Workbook_BeforeClose → hide demo sheet very hidden
Workbook_BeforeSave  → do not hide demo sheet
```

The save rule matters because AutoSave can fire while the user is actively working on the demo sheet. Hiding the sheet during save would feel unpredictable.

---

## 🎛️ Ribbon toggle behavior

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/Ribbon_Demo-Toggle-217346">
  <img alt="Behavior" src="https://img.shields.io/badge/Behavior-Show_or_Hide-blue">
</p>

`Ribbon_Demo` behaves as a toggle, but the decision must be taken from the
sheet's state **before** the sheet is ensured to exist:

```text
absent before      → build, then show and activate
existed, visible   → hide very hidden
existed, hidden    → show and activate
```

`xlSheetHidden` and `xlSheetVeryHidden` are one pre-existing state here, so a
demo sheet hidden either way is shown by the next click.

> [!WARNING]
> Reading `DemoSheet.Visible` *after* ensuring the sheet exists does not work,
> and earlier versions of this page recommended exactly that. Ensuring the sheet
> builds it visible, so the check cannot distinguish a sheet the command just
> created from one the user already had open. Up to `v1.2.1` the first click
> built the demo sheet and immediately hid it again, and the button appeared to
> do nothing ([#64](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/64)).

This gives the user one Ribbon button for both opening and closing the demo surface.

---

## 🛡️ Safe hiding rule

<p align="left">
  <img alt="Safety" src="https://img.shields.io/badge/Safety-At_least_one_visible_sheet-217346">
</p>

Excel does not allow all worksheets in a workbook to be hidden. Before hiding the demo sheet, the project should resolve a safe visible non-demo worksheet.

Recommended helper:

```vb
DP_DemoSheet_GetSafeVisibleSheet
```

If no visible non-demo worksheet is available, the hide operation should exit safely.

---

## ✅ Demo lifecycle checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/Checklist-Demo_lifecycle-brightgreen">
</p>

- ✅ Demo sheet name is stable: `DATE PICKER DEMO`
- ✅ Demo sheet is very hidden on workbook open
- ✅ Ribbon demo button builds and shows the sheet when it does not exist
- ✅ Ribbon demo button shows the sheet when hidden
- ✅ Ribbon demo button hides the sheet when visible
- ✅ Demo sheet is very hidden before workbook close
- ✅ Demo sheet is not hidden during save when AutoSave is used
- ✅ Hiding exits safely if no other visible worksheet is available
