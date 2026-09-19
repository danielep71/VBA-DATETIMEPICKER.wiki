# 🪟 Borderless Drag and WinAPI

<p align="left">
  <img alt="Drag" src="https://img.shields.io/badge/Borderless_drag-Supported-217346">
  <img alt="WinAPI" src="https://img.shields.io/badge/WinAPI-ReleaseCapture_SendMessage-blue">
  <img alt="Fallback" src="https://img.shields.io/badge/Fallback-safe_noop-orange">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

A borderless UserForm looks cleaner, but removing the native title bar also removes the normal Windows drag surface. The Date / Time Picker can restore practical movement by assigning drag behavior to a custom passive header surface.

---

## 🧭 Design policy

<p align="left">
  <img alt="Policy" src="https://img.shields.io/badge/Policy-Passive_surface_only-217346">
  <img alt="Controls" src="https://img.shields.io/badge/Controls-Do_not_intercept_clicks-orange">
</p>

Use only a passive surface as the drag area.

Recommended:

```text
Lbl_HeaderBanner      → drag surface
Lbl_HeaderMonth       → month picker action
Lbl_HeaderYear        → year picker action
Lbl_PrevMonth         → previous month action
Lbl_NextMonth         → next month action
Lbl_PrevYear          → previous year action
Lbl_NextYear          → next year action
Lbl_HeaderSettings    → settings action
```

Do not enable drag on active controls. This avoids accidental movement when the user intends to navigate or open a panel.

---

## 🧰 Helper responsibilities

<p align="left">
  <img alt="Module" src="https://img.shields.io/badge/Module-M_DatePicker-6f42c1">
  <img alt="Form" src="https://img.shields.io/badge/Form-UF_Form_BeginDrag-blue">
  <img alt="Hook" src="https://img.shields.io/badge/Hook-MouseDown_router-orange">
</p>

The feature should be split across three layers:

```text
M_DatePicker
    M_Window_BeginUserFormDrag
        - resolves the form window handle through M_Window_GetUserFormHwnd
        - calls ReleaseCapture
        - sends WM_NCLBUTTONDOWN / HTCAPTION

UF_DatePicker
    UF_Form_BeginDrag
        - public form method
        - delegates to M_Window_BeginUserFormDrag Me

cDatePickerLabelHook
    the hooked label's MouseDown event
        - checks the DragEnabled flag set at Initialize
        - routes to UF_Form_BeginDrag on the owner form
```

This keeps WinAPI implementation out of the form and out of the hook class.

---

## 🔒 Applying the borderless style is transactional

<p align="left">
  <img alt="Routine" src="https://img.shields.io/badge/routine-M__Window__RemoveTitleBar-6f42c1">
  <img alt="Result" src="https://img.shields.io/badge/returns-DP__WindowStyleResult-217346">
</p>

Removing the title bar is not one operation. The style write and the frame
refresh are separate native calls, and the first can succeed while the second
fails — leaving a window whose style says borderless and whose frame still shows
a title bar.

`M_Window_RemoveTitleBar` therefore treats the sequence as a transaction and
returns what happened:

```vb
Public Type DP_WindowStyleResult
    Attempted           As Boolean
    Applied             As Boolean
    Committed           As Boolean
    RolledBack          As Boolean
    RecoveryRequired    As Boolean
    FailedStep          As String
    LastApiError        As Long
End Type
```

The window always ends in one of three states:

```text
Applied            the borderless style is fully in effect
RolledBack         the original style was restored; the native title bar is usable
RecoveryRequired   no known good state; unload and rebuild the form
```

A failure **before** the style is committed leaves the window untouched. A
failure **after** it restores the original style and refreshes the frame. If that
rollback itself fails, `RecoveryRequired` is reported and `FailedStep` still
names the original failure — a failed rollback must not overwrite the diagnostic
that made rollback necessary.

Bare-call syntax still compiles, so a caller that ignores the result behaves as
before.

> [!NOTE]
> There is deliberately no shortcut for a caption bit that is already clear. The
> bit being clear proves a previous style write succeeded; it proves nothing
> about the frame refresh that should have followed. Skipping the refresh on that
> basis would make a half-applied window permanently unrepairable, because every
> retry would see the bit clear and report success.
>
> Repeating the refresh on an already-borderless window is harmless, which is
> what makes a second call a valid recovery.

---

## 🧪 Test matrix

<p align="left">
  <img alt="Tests" src="https://img.shields.io/badge/Tests-Drag_surface-217346">
  <img alt="Compatibility" src="https://img.shields.io/badge/Compatibility-32%2F64_bit-blue">
</p>

Test the feature in these states:

| Scenario | Expected result |
|---|---|
| WinAPI available, borderless style on | header banner drags the form |
| WinAPI available, native title bar visible | native title bar can still drag; custom surface may also work |
| WinAPI unavailable | drag helper exits safely |
| Month/year label clicked | normal click action fires |
| Navigation arrow clicked | normal navigation action fires |
| Settings icon clicked | settings panel opens |
| Passive header banner dragged | form moves |

---

## 🛟 Troubleshooting

<p align="left">
  <img alt="Troubleshooting" src="https://img.shields.io/badge/Troubleshooting-Window_handle-orange">
</p>

If the form does not move:

- Confirm the form caption is not blank
- Confirm the caption is sufficiently unique while the form is open
- Confirm `M_Platform_CanUseWinAPI` returns True
- Confirm the drag-enabled label hook is stored in a live collection
- Confirm the active surface is passive and receives MouseDown
- Confirm `UF_Form_BeginDrag` is Public

> [!IMPORTANT]
> The first two are not hygiene items. The window handle is resolved by
> `M_Window_GetUserFormHwnd` through
> `FindWindow("ThunderDFrame", <form caption>)`, so the caption **is** the lookup
> key. A blank caption makes the function return zero immediately, and a caption
> shared with another open UserForm can resolve the wrong window.
>
> This is why the caption is not purely cosmetic:
> [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88) aligns the
> user-facing names, and any change to `DP_FORM_CAPTION` must keep it non-blank
> and distinctive enough to identify this form while it is open.

---

## ✅ Drag checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/Checklist-Borderless_drag-brightgreen">
</p>

- ✅ `ReleaseCapture` and `SendMessage` are declared for 32-bit and 64-bit Office
- ✅ `M_Window_BeginUserFormDrag` is best-effort and Windows-only
- ✅ `UF_Form_BeginDrag` is Public
- ✅ only passive header surfaces are drag-enabled
- ✅ active controls keep normal click behavior
- ✅ Mac / unsupported platforms fail safely

