# 🖱️ Ribbon, In-Grid Icon, Context Menu and Keyboard

<p align="left">
  <img alt="Entry_Points" src="https://img.shields.io/badge/entry_points-ribbon_grid_icon_context_menu_keyboard-217346">
  <img alt="UX" src="https://img.shields.io/badge/UX-worksheet_friendly-blue">
  <img alt="Cleanup" src="https://img.shields.io/badge/cleanup-important-orange">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted lifecycle clarification — 2026-10-29:** the helper/recipe prose
> below was checked against `e4a3303479e4fbb8040bb680926df4620b311bd1`.
> The earlier page review baseline remains historical; v1.2.3 is unreleased,
> with final package evidence tracked in #122. No runtime tests are claimed.

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

The Date / Time Picker provides multiple entry points so users can open it naturally from worksheet workflows.


---

## 🎛️ Ribbon callbacks

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/feature-Ribbon_callbacks-217346">
  <img alt="Callbacks" src="https://img.shields.io/badge/callbacks-Show_Reset_Demo-blue">
</p>

Ribbon buttons are optional but useful for a polished workbook or add-in package.

Recommended callback entry points:

```vb
Ribbon_ShowPicker
Ribbon_Reset
Ribbon_Demo
```

Policy:

```text
Ribbon_ShowPicker   → DP_Show
Ribbon_Reset        → DP_Start when no provider holds the lease, otherwise
                      DP_RepairRuntime; reports success only from the
                      recorded outcome
Ribbon_Demo         → build DATE PICKER DEMO on first use, then toggle it
```

`Ribbon_Demo` decides from the sheet's state **before** the sheet is ensured to
exist, because ensuring it builds it visible. See
[[Ribbon integration|Ribbon-Integration]].

> [!NOTE]
> Up to `v1.2.2`, `Ribbon_Reset` reported success whenever `DP_RepairRuntime`
> returned, including after a refusal. Since `v1.2.3` it reads the recorded
> outcome, so a refused repair shows only the refusal ([#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89)).

Ribbon callbacks should live in a standard module and should delegate to the normal public API rather than duplicating DatePicker logic.

---

## 📌 In-grid icon

<p align="left">
  <img alt="Feature" src="https://img.shields.io/badge/feature-in_grid_icon-217346">
  <img alt="Object" src="https://img.shields.io/badge/object-worksheet_shape-blue">
  <img alt="Performance" src="https://img.shields.io/badge/performance-hide_move_reuse-brightgreen">
</p>

The in-grid icon is a worksheet shape shown near eligible cells. It is intended to feel contextual without polluting workbook content.

Policy:

```text
Eligible selection       → show or move icon
Non-eligible selection   → hide icon
Feature disabled         → remove tracked icon
Save/print/close         → purge all DatePicker icons, depending on workbook policy
```

Important routines:

```vb
M_GridIcon_ShowOrMove
M_GridIcon_Hide
M_GridIcon_PreCreateHidden
M_GridIcon_Remove
M_GridIcon_PurgeAll
```

---

## 🧠 Why hide instead of delete on selection changes

<p align="left">
  <img alt="Policy" src="https://img.shields.io/badge/policy-selection_refresh-217346">
  <img alt="Reason" src="https://img.shields.io/badge/reason-reduce_flicker-blue">
</p>

Selection changes can fire constantly. Recreating shapes repeatedly is expensive and visually noisy.

Therefore:

```text
High-frequency non-eligible selection → M_GridIcon_Hide
```

But when the user disables the feature:

```text
Feature disabled → M_GridIcon_Remove
```

And at hard workbook boundaries:

```text
BeforePrint / BeforeClose → M_GridIcon_PurgeAll
BeforeSave                → optional; avoid disruptive cleanup when AutoSave is enabled
```

---

## 🧷 Context menu

<p align="left">
  <img alt="Feature" src="https://img.shields.io/badge/feature-right_click_menu-217346">
  <img alt="Tag" src="https://img.shields.io/badge/tag-VBA_DATETIMEPICKER-blue">
</p>

The context-menu entry uses a stable legacy tag:

```vb
DP_CONTEXT_MENU_TAG = "VBA_DATETIMEPICKER"
```

Keep this stable for cleanup and compatibility.

The user-facing caption comes from a constant in the module:

```vb
DP_CONTEXT_MENU_CAPTION = "Date / Time Picker"
```

> [!NOTE]
> Since `v1.2.3` this matches the form title, the Ribbon group and the message
> boxes: the component shows one name everywhere, **Date / Time Picker**
> ([#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88)). The entry is registered on every command bar named `Cell` or
> `List Range Popup`, so it also appears in Page Layout view ([#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114)).
> If the entry has been removed after startup, the manager restores it from
> `SheetBeforeRightClick`, before the menu opens, for the copy that owns the
> runtime and only while the right-click setting is enabled ([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113)).
>
> The caption is display text and safe to change. `DP_CONTEXT_MENU_TAG` above is
> **not**: it is what cleanup uses to find these controls, and renaming it
> strands every entry an older copy registered.

Important routines:

```vb
M_ContextMenu_Update
M_ContextMenu_Remove
```

Use `DP_Stop` for workbook close and `DP_RepairRuntime` from the owning copy for
repair. `M_ContextMenu_Remove` is a low-level helper used inside those owned
transactions; it does not independently verify provider ownership.

---

## ⌨️ Keyboard shortcut

<p align="left">
  <img alt="Feature" src="https://img.shields.io/badge/feature-keyboard_shortcut-217346">
  <img alt="Shortcut" src="https://img.shields.io/badge/shortcut-Ctrl_%2B_Shift_%2B_D-orange">
</p>

Default shortcut:

```text
Ctrl + Shift + D
```

Bound through `Application.OnKey` using the key string in
`DP_KEYBOARD_SHORTCUT_KEY`, currently `"^+d"`, to a workbook-qualified
`DP_OpenForActiveCell`.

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

Important routines:

```vb
M_KeyboardShortcut_Update
M_KeyboardShortcut_Remove
```

`Ctrl + Shift + D` is one of three interactive entry points, alongside the
right-click entry and the in-grid icon. Each is configured independently, and
**disabling the other two does not enable it**.

An earlier release forced the shortcut on when right-click and the in-grid icon
were both disabled, to avoid a configuration with no entry point.
`Application.OnKey` is a session-wide binding, so that rule took the key —
possibly from another add-in — on behalf of a user who had turned the shortcut
off. It no longer does.

Zero built-in interactive entry points is now a permitted configuration. The
picker is then opened through `DP_Show`, `Ribbon_ShowPicker`, or a button you
provide.

> [!NOTE]
> Excel exposes no way to read the current `Application.OnKey` assignment, so
> enabling the shortcut may silently replace one another workbook or add-in made,
> and disabling it restores Excel's **default** handling rather than what was
> displaced. If `Ctrl + Shift + D` matters to something else in your session,
> disable the DatePicker shortcut as shown above.

---

## 🧯 Cleanup recipes

<p align="left">
  <img alt="Recipes" src="https://img.shields.io/badge/recipes-cleanup-orange">
  <img alt="Safety" src="https://img.shields.io/badge/safety-best_effort-blue">
</p>

Low-level removal helpers (diagnostic use only after establishing ownership;
this sequence is not a complete or ownership-aware shutdown):

```vb
M_ContextMenu_Remove
M_KeyboardShortcut_Remove
M_GridIcon_PurgeAll
```

`M_GridIcon_PurgeAll` removes only shapes it can prove the component owns. The
`DP_GridIcon` name selects candidates; ownership is proven by a marker in
`AlternativeText`, and a shape without a valid one is left completely untouched.
An unrelated shape that happens to share the name survives a purge.

Repair after a broken test only while this copy still holds its ownership
token. After a project reset or re-import, follow the stranded-lease guidance
in [Troubleshooting](Troubleshooting) instead:

```vb
DP_RepairRuntime
```

Focused save/print cleanup in an already-owned session (these direct helpers
do not establish provider ownership):

```vb
DP_Close
M_GridIcon_PurgeAll
```

Before workbook close:

```vb
DP_Stop
```

> [!WARNING]
> Do not hand-roll shutdown from the helpers above. Clearing `gDP_Manager` and
> calling the removal helpers individually bypasses ownership verification and
> leaves the provider lease held, stranding it for the rest of the Excel
> session. It also skips the cleanup transaction: `DP_Stop` attempts every step
> even after one fails, records what did not complete, and releases the lease
> only once critical cleanup is proven clean.
>
> See [[Workbook lifecycle|Workbook-Lifecycle]] for the supported shutdown path.

---

## ✅ Integration checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-entry_points-brightgreen">
  <img alt="Artifacts" src="https://img.shields.io/badge/artifacts-controlled-blue">
</p>

- ✅ right-click menu caption comes from `DP_CONTEXT_MENU_CAPTION`
- ✅ command-bar tag remains `VBA_DATETIMEPICKER`
- ✅ keyboard shortcut is removed on close
- ✅ grid icon is hidden during normal selection churn
- ✅ grid icon is removed when disabled
- ✅ grid icons are purged before save/print/close
- ✅ repair macro restores entry points after interrupted macros
- ✅ Ribbon callbacks delegate to `DP_Show`, `DP_Start` (Reset, when no provider holds the lease) or `DP_RepairRuntime`, and the demo-sheet build-then-toggle path
- ✅ `Ctrl + Shift + D` is bound while the shortcut setting is enabled (the default) and removed when it is disabled
