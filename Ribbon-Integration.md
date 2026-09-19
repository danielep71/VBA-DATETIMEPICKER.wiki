# 🎛️ Ribbon Integration

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/RibbonX-callback_ready-217346">
  <img alt="Callbacks" src="https://img.shields.io/badge/callbacks-Public_Sub-blue">
  <img alt="Standard Module" src="https://img.shields.io/badge/location-standard_module-orange">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

The Date / Time Picker can be exposed through Excel Ribbon buttons by mapping RibbonX `onAction` callbacks to public VBA procedures.

Ribbon support is intentionally callback-based:

- 🎛️ Ribbon layout belongs to the workbook / add-in RibbonX XML
- 🧰 callback procedures live in a standard VBA module
- 🧠 callbacks delegate to the normal DatePicker public API
- 🧹 runtime repair remains available through a dedicated Ribbon action
- 📘 the demo worksheet can be opened or hidden through a Ribbon toggle

---

## 🧩 Recommended callbacks

<p align="left">
  <img alt="Callbacks" src="https://img.shields.io/badge/callbacks-Show_Reset_Demo-217346">
  <img alt="Policy" src="https://img.shields.io/badge/policy-thin_wrappers-blue">
</p>

| Callback | Purpose |
|---|---|
| `Ribbon_ShowPicker` | Opens or refreshes the Date / Time Picker |
| `Ribbon_Reset` | Repairs DatePicker runtime state through `DP_RepairRuntime` |
| `Ribbon_Demo` | Builds the `DATE PICKER DEMO` worksheet on first use, then toggles it |

The callbacks should stay thin. They should not duplicate calendar logic, write-back logic, settings logic, or manager logic.

---

## 🧾 Example RibbonX mapping

<p align="left">
  <img alt="RibbonX" src="https://img.shields.io/badge/XML-customUI14.xml-217346">
  <img alt="Office" src="https://img.shields.io/badge/schema-2009%2F07-blue">
</p>

This is what the project actually ships in `src/ribbon/customUI14.xml`:

```xml
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab idMso="TabHome">
        <group id="grpDateTimePicker"
               label="DateTime Picker">
          <splitButton id="spbDateTimePicker" size="large">
            <button id="btnShowPicker"
                    label="Show Picker"
                    image="DP_GridIcon_64"
                    onAction="Ribbon_ShowPicker"/>

            <menu id="mnuDateTimePicker"
                  itemSize="large">
              <button id="BtnMenu_Reset"
                      label="Reset"
                      image="reset"
                      onAction="Ribbon_Reset"/>

              <button id="BtnMenu_Demo"
                      label="Demo"
                      image="demo"
                      onAction="Ribbon_Demo"/>

            </menu>
          </splitButton>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
```

Three things about it are deliberate and easy to get wrong when adapting it:

- It attaches to the **Home** tab through `idMso="TabHome"` rather than creating
  a tab of its own, so the picker sits beside the commands a user is already in.
- `Show Picker` is the primary action of a `splitButton`, with `Reset` and `Demo`
  in its menu. Those two are maintenance and demonstration actions and are
  deliberately one click further away.
- The images are custom package resources (`DP_GridIcon_64`, `reset`, `demo`),
  not `imageMso` built-ins. A copy of this XML into a workbook without those
  resources will not render the icons.

If you are building your own layout, only the `onAction` names are fixed.
Everything else — tab, group, labels, images, structure — is yours to choose.

---

## 🧠 Runtime behavior

<p align="left">
  <img alt="Runtime" src="https://img.shields.io/badge/runtime-delegate_to_API-217346">
  <img alt="Repair" src="https://img.shields.io/badge/repair-user_confirmed-orange">
</p>

Recommended callback policy:

```text
Ribbon_ShowPicker
    → DP_Show

Ribbon_Reset
    → DP_RepairRuntime
    → informational success message

Ribbon_Demo
    → capture whether the demo sheet exists, and whether it is visible
    → ensure the sheet exists, building it if it does not
    → absent before      → show and activate
    → existed, visible   → hide very hidden
    → existed, hidden    → show and activate
```

The state is captured **before** the sheet is ensured, because ensuring it builds
it visible. Reading visibility afterwards cannot tell a sheet this command just
created from one the user already had open — which is why, up to `v1.2.1`, the
first click built the demo sheet and immediately hid it again, so the command
appeared to do nothing.

`xlSheetHidden` and `xlSheetVeryHidden` are one pre-existing state for this
decision, so a demo sheet hidden either way is shown by the next click. Host
resolution is unchanged.

The reset success message is useful because repair can complete without an
obvious visible change.

> [!WARNING]
> `Ribbon_Reset` reports success whenever `DP_RepairRuntime` returns without
> raising — and repair **returns without raising when it refuses**. A copy that
> does not own the provider lease therefore produces a refusal notice followed by
> "runtime repair completed successfully", which is contradictory and misleading:
>
> ```text
> DP_RepairRuntime | Refused | Another DatePicker provider owns this Excel
> session, or ownership could not be verified
> Date / Time Picker runtime repair completed successfully.
> ```
>
> A callback that reports an outcome should read the outcome rather than assume
> it from the absence of an error.

---

## 🧯 Error handling

<p align="left">
  <img alt="Error" src="https://img.shields.io/badge/error_handling-required-orange">
  <img alt="Diagnostics" src="https://img.shields.io/badge/diagnostics-messagebox_%2B_Immediate_Window-blue">
</p>

Ribbon callbacks should report errors explicitly because otherwise Ribbon failures may appear to do nothing.

Recommended helper pattern:

```vb
Private Sub Ribbon_ReportError( _
    ByVal ProcedureName As String, _
    ByVal ErrorNumber As Long, _
    ByVal ErrorDescription As String)

    VBA.MsgBox _
        "Date / Time Picker Ribbon action failed." & VBA.vbCrLf & VBA.vbCrLf & _
        "Procedure: " & ProcedureName & VBA.vbCrLf & _
        "Error: " & VBA.CStr(ErrorNumber) & VBA.vbCrLf & _
        "Description: " & ErrorDescription, _
        vbExclamation, _
        DP_MSGBOX_TITLE

End Sub
```

---

## ✅ Ribbon checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-Ribbon-brightgreen">
</p>

- ✅ callbacks are public
- ✅ callbacks are in a standard module
- ✅ RibbonX `onAction` names match VBA procedure names exactly
- ✅ `Ribbon_ShowPicker` delegates to `DP_Show`
- ✅ `Ribbon_Reset` delegates to `DP_RepairRuntime`
- ✅ `Ribbon_Reset` reports the repair outcome to the user
- ✅ `Ribbon_Demo` toggles the demo worksheet
- ✅ demo sheet is not hidden on save when AutoSave is used
