# 📘 Demo Sheet Lifecycle

<p align="left">
  <img alt="Demo" src="https://img.shields.io/badge/Demo_sheet-DATE_PICKER_DEMO-217346">
  <img alt="Visibility" src="https://img.shields.io/badge/Visibility-xlSheetVeryHidden-orange">
  <img alt="AutoSave" src="https://img.shields.io/badge/AutoSave-Do_not_hide_on_save-blue">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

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

This gives the user one Ribbon button for both opening and closing the demo
surface.

### Routines

```text
DP_Demo_EnsureDemoSheet       returns the demo sheet, building it if absent
DP_Demo_CreateDemoSheet       builds the sheet from source
DP_DemoSheet_Show             shows and activates it
DP_DemoSheet_HideVeryHidden   hides it, after resolving a safe visible sheet
```

`Ribbon_Demo` is the only supported caller of the toggle decision. The routines
above are the pieces it uses, and are also what a workbook lifecycle handler
calls directly — `Workbook_Open` and `Workbook_BeforeClose` call
`DP_DemoSheet_HideVeryHidden`.

> [!NOTE]
> `Ribbon_HideDemo` also exists in source, as a `Public` callback taking an
> `IRibbonControl`. No button in the shipped `customUI.xml` invokes it, and
> `Ribbon_Demo` already hides a visible demo sheet, so it has no reachable
> channel and no distinct purpose. Do not build against it; its classification
> or removal is owned by
> [#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25).

---

## 🛡️ Safe hiding rule

<p align="left">
  <img alt="Safety" src="https://img.shields.io/badge/Safety-At_least_one_visible_sheet-217346">
</p>

Excel does not allow every worksheet in a workbook to be hidden. Before hiding
the demo sheet, `DP_DemoSheet_HideVeryHidden` resolves a safe visible non-demo
worksheet and activates it first. If none exists, the hide exits without doing
anything rather than raising.

That resolution is internal — `DP_DemoSheet_GetSafeVisibleSheet` is `Private`
and has no public entry point. Call the hide routine and let it handle the rule.

---

## ✅ Demo lifecycle checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/Checklist-Demo_lifecycle-brightgreen">
</p>

- ✅ Demo sheet name comes from `DP_DEMO_SHEET_NAME`, currently `DATE PICKER DEMO`
- ✅ Demo sheet is very hidden on workbook open
- ✅ Ribbon demo button builds and shows the sheet when it does not exist
- ✅ Ribbon demo button shows the sheet when hidden
- ✅ Ribbon demo button hides the sheet when visible
- ✅ Demo sheet is very hidden before workbook close
- ✅ Demo sheet is not hidden during save when AutoSave is used
- ✅ Hiding exits safely if no other visible worksheet is available
