# 📦 Installation and Import

<p align="left">
  <img alt="Install" src="https://img.shields.io/badge/Install-Source_import-217346">
  <img alt="Add-in" src="https://img.shields.io/badge/Add--in-.xlam_available-6f42c1">
  <img alt="Project" src="https://img.shields.io/badge/Project-Excel_VBA-blue">
  <img alt="Compatibility" src="https://img.shields.io/badge/Compatibility-Workbook_or_addin-6f42c1">
  <img alt="Ribbon" src="https://img.shields.io/badge/RibbonX-Optional-orange">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

> **Follow-up alignment — 2026-11-14:** the sections changed in this pass were
> checked against [`15bd6c5`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/15bd6c5b7fcb0bad244211875caefa29f8c4f42e) on `release/v1.2.3`.

This page explains how to import the Date / Time Picker into an Excel VBA project and preserve the source layout cleanly in GitHub.

---

## 🗂️ Recommended repository structure

<p align="left">
  <img alt="Structure" src="https://img.shields.io/badge/Structure-Source_only-217346">
  <img alt="Source_Control" src="https://img.shields.io/badge/Source_Control-GitHub_ready-blue">
</p>

Recommended layout:

```text
VBA-DATETIMEPICKER/
├─ src/
│  ├─ modules/
│  │  └─ M_DatePicker.bas
│  ├─ classes/
│  │  ├─ cDatePickerManager.cls
│  │  └─ cDatePickerLabelHook.cls
│  ├─ forms/
│  │  ├─ UF_DatePicker.frm
│  │  └─ UF_DatePicker.frx
│  └─ ribbon/
│     ├─ customUI.xml            # optional RibbonX layout
│     ├─ _rels/customUI.xml.rels # image id -> file mapping
│     └─ images/                 # DP_GridIcon_64, reset, demo
├─ test/
│  └─ M_cDP_Test.bas             # regression pack
├─ tools/                        # repository checks and diagnostic tooling (Python)
├─ demo/
│  ├─ M_DEMO_BUILDER.bas         # builds the demo workbook from source
│  └─ M_DP_DEMO.bas
├─ dist/
│  └─ README.md                  # points to the Releases page
├─ docs/
│  ├─ BUG_REPORT_DETAILS.md
│  ├─ FEATURE_REQUEST_DETAILS.md
│  └─ RELEASE_CERTIFICATION_TEMPLATE.md
├─ assets/                       # screenshots, artwork, social preview (SVG source + PNG)
├─ .github/
│  ├─ ISSUE_TEMPLATE/
│  ├─ PULL_REQUEST_TEMPLATE.md
│  └─ workflows/
├─ .editorconfig
├─ .gitattributes                # line-ending policy — see below
├─ .gitignore
├─ .nojekyll
├─ index.html                    # project landing page
├─ pyproject.toml                # settings for the Python tooling checks
├─ VERSION                       # authoritative current project version
├─ README.md
├─ INSTALLATION.md
├─ CONTRIBUTING.md
├─ RELEASING.md
├─ CHANGELOG.md
├─ SECURITY.md
├─ CODE_OF_CONDUCT.md
├─ LICENSE
└─ NOTICE
```

> [!CAUTION]
> `.gitattributes` is load-bearing, not housekeeping. It fixes CRLF for the
> exported VBA sources and LF for Markdown, which is what lets a `.bas` or `.frm`
> survive a round trip through git and back into the VBE. Committing exported
> source with the wrong line endings, or removing this file, can corrupt every
> module at once in a way that is not visible in a diff.

> [!IMPORTANT]
> **No demo workbook is tracked in the repository.** Through `v1.2.0` this page
> showed `demo/DatePicker Demo.xlsm`, which does not exist and never did under the
> current distribution model. `demo/` holds the reviewable VBA source that
> *builds* the workbook; the built `.xlsm` is published as a GitHub Release asset.
> `dist/` is likewise source-only — the `.xlam` is a Release asset and is excluded
> by `.gitignore`.
>
> The Wiki is a separate repository (`VBA-DATETIMEPICKER.wiki`) and is not a
> folder inside this tree, as the earlier listing implied.

The `.frx` file is only present when the form export needs binary companion storage. If the `.frm` contains an `OleObjectBlob = "UF_DatePicker.frx":0000` reference, the `.frx` file must be committed with the `.frm` file.

---

## 📥 Import order

<p align="left">
  <img alt="Import" src="https://img.shields.io/badge/Import-Safe_order-brightgreen">
  <img alt="Forms" src="https://img.shields.io/badge/Forms-With_frx-orange">
</p>

A safe import order is:

1. Import `M_DatePicker.bas`
2. Import `cDatePickerManager.cls`
3. Import `cDatePickerLabelHook.cls`
4. Import `UF_DatePicker.frm`
5. Ensure `UF_DatePicker.frx` is in the same folder during import if present
6. Import `M_DP_DEMO.bas` and `M_DEMO_BUILDER.bas`
7. Compile the VBA project
8. Add workbook lifecycle hooks
9. Copy `src/ribbon/` into the package's `customUI/` folder if Ribbon buttons are required (XML, `_rels` and `images`), and point the package's root relationship at `customUI/customUI.xml` with the Office 2007 extensibility type (see [RELEASING.md](https://github.com/danielep71/VBA-DATETIMEPICKER/blob/main/RELEASING.md#7-build-release-artifacts))
10. Run `DP_Start`

> [!IMPORTANT]
> Step 6 is not optional. `M_DatePicker` exposes the Ribbon demo command, which
> calls `DP_Demo_EnsureDemoSheet` in `M_DP_DEMO.bas`, which in turn calls
> `M_DEMO_BUILDER.bas`. Omitting the demo source leaves an unresolved reference
> at **Debug → Compile VBAProject**.
>
> ```text
> M_DatePicker.bas  ->  M_DP_DEMO.bas  ->  M_DEMO_BUILDER.bas
> M_cDP_Test.bas    ->  M_DEMO_BUILDER.bas
> ```
>
> The regression pack needs `M_DEMO_BUILDER.bas` in its own right. Production
> source depending on demonstration source is recorded as current fact rather
> than intended architecture; removing it is
> [#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86).

In the VBE, use:

```text
File → Import File...
```

Then select each exported source file.

---

## 🧩 Installing the prebuilt add-in (`.xlam`)

<p align="left">
  <img alt="Add-in" src="https://img.shields.io/badge/Add--in-.xlam-6f42c1">
  <img alt="Audience" src="https://img.shields.io/badge/Audience-End_users-217346">
  <img alt="Source" src="https://img.shields.io/badge/Source-No_VBA_needed-blue">
</p>

For end users who want the picker available across Excel without importing the source, install the packaged add-in instead:

1. Download the `.xlam` asset from the [latest release](https://github.com/danielep71/VBA-DATETIMEPICKER/releases/latest). The filename carries the version as `DATETIMEPICKER.vX.Y.Z.xlam` — for the current release, `DATETIMEPICKER.v1.2.2.xlam` — so take the exact name from the Release page rather than assuming it.
2. Verify its SHA-256 against the value published on that release **before** enabling macros:

   ~~~text
   certutil -hashfile "<asset filename>" SHA256
   ~~~

   Stop if it does not match. A mismatch means the file is not the published artifact, whatever it is called.
3. Right-click the file → **Properties** → tick **Unblock** → **OK** (clears the downloaded-from-internet block that otherwise prevents macros from running).
4. In Excel: **File → Options → Add-ins → Manage: Excel Add-ins → Go… → Browse…**, select the `.xlam`, and tick it in the list.
5. Close and reopen Excel so the add-in loads in a clean session.
6. The picker is then available through its Ribbon button, right-click entry, and `Ctrl + Shift + D` in every workbook. The shortcut is on by default; to turn it off, run `M_Settings_SetEnableKeyboardShortcut False` (the settings panel has no checkbox for it).

To remove it, clear the checkbox in the same dialog **and** delete the file.
Clearing the checkbox alone leaves it registered for re-enabling; deleting the
file alone leaves Excel reporting a missing add-in at every start.

The `.xlam` is a binary build artifact and is **not tracked in source control** — it is published only as a release asset. To embed the picker inside a workbook you redistribute, use the source-import path above so the code travels with your file.

---

## 🔐 Only one copy per Excel session

<p align="left">
  <img alt="Rule" src="https://img.shields.io/badge/Rule-One_provider-217346">
  <img alt="Second copy" src="https://img.shields.io/badge/Second_copy-Refused-orange">
</p>

Do not run the add-in and an embedded copy at the same time, and do not open two
embedded copies together.

Every copy registers the same application-wide resources under the same fixed
identifiers — the `Ctrl + Shift + D` binding, the right-click entry, the in-grid
icon names. Two copies would each register the same things, and either one's
shutdown would remove the other's.

From `v1.2.0` this is enforced rather than advised. The first copy to start
claims a **provider lease**; a second copy is refused with an explanation and
registers nothing. A refused copy also cannot tear the owner down — `DP_Stop` and
`DP_RepairRuntime` decline unless the caller can prove it owns the lease.

One narrow path covers a lease that vanished from under its owner. When
`DP_Stop` runs, or the user right-clicks a cell, a copy that still holds its
ownership token but finds no lease at all reclaims the free lease silently, then
stops as the owner or, when the setting is enabled, restores its right-click
entry. A lease held by another copy is never taken. A `DP_Stop` that still
cannot prove ownership touches nothing, shows no message and writes one line to
the Immediate window
([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113)).

The lease lives for the Excel process. Closing the owning workbook releases it;
so does closing Excel.

### The lease only protects participating copies

A copy from before `v1.2.0` has no lease code. It registers unconditionally and
never checks whether another copy owns the session:

```text
two v1.2.1-or-later copies        second copy refused on every entry path
v1.2.1-or-later + v1.2.0 copy     v1.2.0 checks the lease only in DP_Start
participating + pre-v1.2.0 copy   no protection in either direction
```

`v1.2.0` introduced the lease, but only `DP_Start` checked it: a refused
`v1.2.0` copy could still register shared state through another entry path and
remove the owner's at its own teardown
([#37](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/37)). Every entry path checks the
lease from `v1.2.1`. A released build cannot be given a check it never had, so
if you run more than one copy, make sure every one of them is `v1.2.1` or
later.

### Recovering a stranded lease

Ownership is proved by a token in VBA module state, while the lease lives for the
process. Resetting the VBA project — or re-importing a module — destroys the
token and leaves the lease, after which every entry point refuses.

Restarting Excel always clears it. If you are certain no other copy is running:

```vb
DP_ForceReleaseProviderLease
```

Use it only then: releasing a lease a live copy still owns lets a second copy
acquire one, which is the configuration this prevents.

---

## 🎛️ Optional RibbonX import

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/RibbonX-Optional-217346">
  <img alt="Callbacks" src="https://img.shields.io/badge/Callbacks-Standard_module-blue">
</p>

Ribbon support has two parts:

```text
VBA callbacks      → Public Sub procedures in a standard module
Ribbon layout      → customUI/customUI.xml inside the workbook or add-in package
```

The VBA callbacks should remain public and thin:

```vb
Ribbon_ShowPicker
Ribbon_Reset
Ribbon_Demo
```

The RibbonX `onAction` names must match the public callback names exactly.

The Ribbon demo button builds the `DATE PICKER DEMO` worksheet on first use,
then toggles it. The decision is taken from the sheet's state **before** the
sheet is ensured to exist:

```text
absent before          → build, then show and activate
existed, hidden        → show and activate
existed, visible       → hide it very hidden
```

`xlSheetHidden` and `xlSheetVeryHidden` are one pre-existing state here. Reading
visibility *after* ensuring the sheet exists does not work: ensuring builds it
visible, so the check cannot tell a sheet the command just created from one the
user already had open — which is why the first click used to build the demo
sheet and immediately hide it again
([#64](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/64)).

Do not hide the demo sheet during `Workbook_BeforeSave` if AutoSave is used, because AutoSave can fire while the user is actively using the demo surface.

---

## 🧱 Class instancing

<p align="left">
  <img alt="Class" src="https://img.shields.io/badge/Class-cDatePickerManager-6f42c1">
  <img alt="Instancing" src="https://img.shields.io/badge/Instancing-Private_recommended-217346">
  <img alt="Scope" src="https://img.shields.io/badge/Scope-Internal_controller-blue">
</p>

If `cDatePickerManager` is intended to be internal to the workbook/add-in, set its class module property:

```text
Instancing = Private
```

When exported, this appears as:

```vb
Attribute VB_Exposed = False
```

This matches the hook class and avoids exposing the manager as part of an external object model.

Keep the manager exposed only if you intentionally provide it as a public automation surface.

---

## 🧪 Compile immediately after import

<p align="left">
  <img alt="Validation" src="https://img.shields.io/badge/Validation-Compile_first-orange">
  <img alt="Safety" src="https://img.shields.io/badge/Safety-Catch_missing_names-blue">
</p>

After import, run:

```text
Debug → Compile VBAProject
```

Compilation should catch:

- missing module/class/form names
- stale settings variable names
- missing references
- bad public/private visibility
- unresolved enums or constants
- broken form/code-behind imports

An unresolved `DP_Demo_EnsureDemoSheet` here means the `demo/` modules were not
imported. They are required to compile — see the import order above.

---

## 🧷 References

<p align="left">
  <img alt="References" src="https://img.shields.io/badge/References-Standard_Excel-217346">
  <img alt="MSForms" src="https://img.shields.io/badge/MSForms-Required-blue">
</p>

The project depends on the standard Excel VBA environment and MS Forms. A
default Excel VBA project already carries what it needs:

```text
Visual Basic For Applications
Microsoft Excel Object Library
OLE Automation
Microsoft Office Object Library
Microsoft Forms 2.0 Object Library
```

The Forms reference is normally added automatically when a UserForm is present.

No reference has to be added by hand. Where the component uses objects outside
that set — `Scripting.Dictionary` for the qualified-name cache and
`MSXML2.DOMDocument.6.0` for Base64 decoding — it creates them through
`CreateObject`, so no design-time reference to the Scripting Runtime or MSXML is
required and none should be added.

---

## 🧹 After import cleanup

> **Targeted correction — 2026-10-29:** startup/repair ownership requirements
> checked against `e4a3303479e4fbb8040bb680926df4620b311bd1`. The earlier page
> review baseline is retained; no new Excel execution is claimed.

<p align="left">
  <img alt="Cleanup" src="https://img.shields.io/badge/Cleanup-Recommended-brightgreen">
  <img alt="Runtime" src="https://img.shields.io/badge/Runtime-Fresh_start-217346">
</p>

After a clean import, follow the startup steps above and use `DP_Start` to
acquire the provider lease. If a previous import/reset stranded a lease, follow
**Recovering a stranded lease** before starting; do not try to repair a runtime
whose ownership token was lost.

For a runtime this copy already owns, the repair command is:

```vb
DP_RepairRuntime
```

Repair runs the same cleanup transaction as
shutdown — every step attempted even after an earlier one fails, each outcome
recorded — and rebuilds the runtime only if that cleanup proved clean. It never
releases the provider lease, and it forces `Application.EnableEvents` back to
`True` deliberately.

> [!NOTE]
> Re-importing a module destroys the VBA-side token that proves lease ownership
> while the lease itself survives in the Excel process, so `DP_RepairRuntime`
> may refuse after an import. See **Recovering a stranded lease** above.

---

## ❓ "I can run macros but can't install add-ins"

<p align="left">
  <img alt="Scenario" src="https://img.shields.io/badge/Scenario-Locked--down_machine-orange">
  <img alt="Answer" src="https://img.shields.io/badge/Use-Source_import-217346">
</p>

This is exactly the situation the source-import path is built for.

**Recommended:** use the **source-import path** (see **Import order** above) when registering
an add-in is unavailable. It avoids add-in registration, but still requires the
complete source set, supported host/references, and permission to edit and run
the VBA project. Macro permission alone does not establish those prerequisites.

**About the add-in:** the `.xlam` requires the ability to register an Excel add-in, which managed
environments often block. Excel does provide a built-in option to auto-load files at startup
(`File → Options → Advanced → "At startup, open all files in"`), and on some setups an `.xlam`
placed in that folder will load from there. Whether that option is available — and whether it is
appropriate to use — depends entirely on your environment and your organization's IT policy, which
you should follow. Treat it as environment-specific, not a supported or guaranteed method. The
source-import path is the dependable answer.
