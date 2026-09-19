# 🧾 Coding Style

<p align="left">
  <img alt="Style" src="https://img.shields.io/badge/Style-Structured_VBA-217346">
  <img alt="Headers" src="https://img.shields.io/badge/Headers-Required-blue">
  <img alt="Comments" src="https://img.shields.io/badge/Comments-Above_executable_lines-6f42c1">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

This project follows a structured VBA style intended for maintainability, reviewability, and enterprise workbook usage.

---

## 🧱 Module and procedure headers

<p align="left">
  <img alt="Headers" src="https://img.shields.io/badge/headers-PURPOSE_to_UPDATED-217346">
  <img alt="Documentation" src="https://img.shields.io/badge/documentation-First_class-blue">
</p>

Routine headers should normally include:

```text
PURPOSE
WHY THIS EXISTS
INPUTS
RETURNS
BEHAVIOR
ERROR POLICY
DEPENDENCIES
NOTES
UPDATED
```

This makes the code self-documenting and helps future maintainers understand not only what the code does, but why it exists.

---

## 💬 Comment placement

<p align="left">
  <img alt="Comments" src="https://img.shields.io/badge/Comments-Above_code-217346">
  <img alt="Declarations" src="https://img.shields.io/badge/Declarations-Inline_allowed-blue">
</p>

Preferred style:

```vb
'Resolve the first-day setting
    NewFirstDay = vbMonday
```

Declaration comments may be inline:

```vb
Dim NewFirstDay As Long     'New first-day setting
```

Avoid comments inside `With ... End With` blocks unless absolutely necessary. The property names are normally self-explanatory.

---

## 🧹 Error handling

<p align="left">
  <img alt="Errors" src="https://img.shields.io/badge/Errors-Explicit_policy-orange">
  <img alt="Cleanup" src="https://img.shields.io/badge/Cleanup-Fail_safe-blue">
</p>

Use controlled error handling for routines that can fail meaningfully:

```vb
On Error GoTo ErrorHandler
```

Use fail-safe suppression for high-frequency or shutdown cleanup paths:

```vb
On Error Resume Next
```

Always make the error policy clear in the header.

### `On Error` state is procedure-local

A called routine cannot arm, disable or replace its caller's handler, whatever it
does to its own. Do **not** re-arm a handler after a call merely because the
callee used `On Error Resume Next` or `On Error GoTo 0`. Re-arm only where the
procedure changed its **own** error mode and needs it back
([#32](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/32)).

The regression harness carried 42 such re-arms and 34 comments asserting the
opposite rule before this was corrected. None of them did anything.

### Capture `Err` before changing error mode

Cleanup runs after the failure that triggered it and can fail in its own right.
Capture `Err.Number` and `Err.Description` into locals **before** any cleanup,
any `Err.Clear`, or any change of error mode, then report from those locals. A
cleanup failure must never displace the failure that caused the cleanup
([#48](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/48)).

`Err.Source` is the exception: it is deliberately re-contextualized to name the
raising procedure and the step it failed in.

---

## 🧩 Naming

<p align="left">
  <img alt="Naming" src="https://img.shields.io/badge/Naming-Semantic_prefixes-217346">
  <img alt="Consistency" src="https://img.shields.io/badge/Consistency-Important-blue">
</p>

Common conventions:

```text
DP_                 public DatePicker entry points or constants
M_                  standard-module helper routines
UF_                 UserForm code-behind routines
m                   private instance/module state prefix
gDP_                global DatePicker runtime state
Lbl_                label controls
Fra_                frame controls
Chk_                checkbox controls
Cbo_                combobox controls
```

Keep technical names stable unless there is a strong reason to break
compatibility. See [[Home]] for which names are load-bearing and why.

### Qualify library calls

Built-in calls are written with their library prefix throughout the project:

```vb
VBA.CStr(Value)
VBA.LenB(Text)
Excel.Application.EnableEvents = True
```

This is deliberate. An unqualified `CStr` or `Application` resolves through the
reference-priority order, so a host workbook or another add-in that exposes a
member of the same name can silently take precedence. Qualifying removes the
ambiguity and makes the intended library visible at the call site.

`UBound` and `LBound` are the exception: they are compiler keywords rather than
members of the `VBA` library, so `VBA.UBound` does not compile.

---

## 🔒 Public vs private

<p align="left">
  <img alt="Visibility" src="https://img.shields.io/badge/Visibility-Intentional-217346">
  <img alt="API" src="https://img.shields.io/badge/API-Minimal-blue">
</p>

Expose only what users or integration code need to call.

Recommended:

- Public macros for startup/open/repair/settings
- Private helpers for internal parsing, formatting, cleanup, and UI mechanics
- `cDatePickerManager` as `Instancing = Private` when used only internally
- `cDatePickerLabelHook` as private/internal

In practice the `Public` surface is wider than the supported API. Test seams,
internal bridges and cross-module helpers are `Public` because Excel,
`Application.Run` and the regression harness must resolve them — not because
they are intended for host code. Several take arguments specifically to stay out
of the macro dialog, which is a mitigation rather than a classification.

Formally separating supported API from internal surface is
[#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25).

`demo/M_DEMO_BUILDER.bas` already declares `Option Private Module`, which keeps
its routines out of the macro dialog while leaving them callable from other
modules in the project. It is currently the only file that does, and it is the
model #25 would extend to the other internal surface.

---

## ✅ Style checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/Checklist-Style-brightgreen">
  <img alt="Review" src="https://img.shields.io/badge/Review-Before_commit-orange">
</p>

- ✅ `Option Explicit` in every module
- ✅ `Option Private Module` where the module is internal
- ✅ Large structured headers
- ✅ Section dividers inside long routines
- ✅ Comments above executable lines
- ✅ Inline comments only for declarations
- ✅ No unnecessary comments inside `With ... End With`
- ✅ Explicit cleanup blocks
- ✅ No unnecessary abstractions
- ✅ Compile after every meaningful edit
