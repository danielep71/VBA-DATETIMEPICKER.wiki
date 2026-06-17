# 🧾 Coding Style

<p align="left">
  <img alt="Style" src="https://img.shields.io/badge/Style-Structured_VBA-217346">
  <img alt="Headers" src="https://img.shields.io/badge/Headers-Required-blue">
  <img alt="Comments" src="https://img.shields.io/badge/Comments-Above_executable_lines-6f42c1">
</p>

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

Keep technical names stable unless there is a strong reason to break compatibility.

---

## 🔒 Public vs private

<p align="left">
  <img alt="Visibility" src="https://img.shields.io/badge/Visibility-Intentional-217346">
  <img alt="API" src="https://img.shields.io/badge/API-Minimal-blue">
</p>

Expose only what users or integration code need to call.

Recommended:

- public macros for startup/open/repair/settings
- private helpers for internal parsing, formatting, cleanup, and UI mechanics
- `cDatePickerManager` as `Instancing = Private` when used only internally
- `cDatePickerLabelHook` as private/internal

---

## ✅ Style checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/Checklist-Style-brightgreen">
  <img alt="Review" src="https://img.shields.io/badge/Review-Before_commit-orange">
</p>

- ✅ `Option Explicit`
- ✅ large structured headers
- ✅ section dividers inside long routines
- ✅ comments above executable lines
- ✅ inline comments only for declarations
- ✅ no unnecessary comments inside `With ... End With`
- ✅ explicit cleanup blocks
- ✅ no unnecessary abstractions
- ✅ compile after every meaningful edit
