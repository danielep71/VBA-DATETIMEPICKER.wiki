# 🧪 Testing and Demo Guide

<p align="left">
  <img alt="Testing" src="https://img.shields.io/badge/testing-smoke_regression_demo-217346">
  <img alt="Scope" src="https://img.shields.io/badge/scope-Excel_runtime-blue">
  <img alt="Status" src="https://img.shields.io/badge/status-manual_friendly-orange">
  <img alt="Ribbon" src="https://img.shields.io/badge/Ribbon-tests_required_if_enabled-217346">
</p>

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) for the sections changed by [#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88), [#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89), [#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90) and [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114); the rest of the page is unchanged since [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

> **Targeted source alignment — 2026-11-09 ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177)):**
> the sections changed in this pass were checked against
> [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46)
> on `release/v1.2.3`. The review points above remain the baseline for the rest
> of the page; no runtime tests are claimed.

> **Follow-up alignment — 2026-11-14:** the sections changed in this pass were
> checked against [`15bd6c5`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/15bd6c5b7fcb0bad244211875caefa29f8c4f42e) on `release/v1.2.3`.

Most DatePicker behavior is covered by an automated regression pack. The manual
tests below remain useful for the parts that depend on Excel UI events, modeless
UserForms, worksheet shapes and command bars — and for the cases the pack cannot
construct, such as two DatePicker copies in one Excel session.

---

## 🤖 Automated regression pack

<p align="left">
  <img alt="Module" src="https://img.shields.io/badge/module-M__cDP__Test-6f42c1">
  <img alt="Suites" src="https://img.shields.io/badge/suites-32_standard-217346">
  <img alt="Output" src="https://img.shields.io/badge/output-TST__DP__RESULTS-blue">
</p>

The pack lives in `test/M_cDP_Test.bas`. Import it alongside the component and
run it from the Immediate window.

> [!IMPORTANT]
> The harness does not stand alone. It calls into `demo/M_DEMO_BUILDER.bas` —
> building its result sheet through `DEMO_Sheet_BuildTemplate` and exercising the
> fast-mode transaction through `DEMO_FastMode_Begin`, `DEMO_FastMode_End`,
> `DEMO_FastMode_Test_ArmFault`, `DEMO_FastMode_ResolveFailure` and
> `tDEMOFastModeState`, and checking the button grid through `DEMO_Btn_AddGrid`,
> `DEMO_DEMOButton_NotAssigned`, `UI_COLOR_PRIMARY_BG` and `UI_COLOR_NEUTRAL_200`
> — so `TST_DP_RunAll` will not compile without that module imported. The harness
> makes no reference to `demo/M_DP_DEMO.bas`.
>
> Separately, the product itself does not compile from `src/` alone:
> `M_DatePicker` reaches `DP_Demo_EnsureDemoSheet` in `demo/M_DP_DEMO.bas`. Both
> demo modules are therefore required for a compilable project. Decoupling the
> harness is tracked as
> [#35](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/35); removing the
> production dependency is
> [#86](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/86).

### Entry points

```vb
TST_DP_RunAll               ' standard pack, no UserForm is shown
TST_DP_RunAll_WithUISmoke   ' adds a brief open/close of UF_DatePicker
```

The current source runs **32 standard suites**; the UI smoke suite adds one.

The latest observed assertion count is **946**, measured on 2026-11-14 at
[`15bd6c5`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/15bd6c5b7fcb0bad244211875caefa29f8c4f42e), the head of
`release/v1.2.3` (same tree as `820a45f`). The run used
[`tools/Certify-Excel.cmd`](#one-command-run-on-windows) on Excel 16.0.20430.20180 64-bit, Windows 11, in
the embedded workbook the tool builds: `State=PASS; Run=946; Passed=946;
Failed=0; CleanupFailures=0`. Earlier figures: **929** at `5f6244b` and **911**
at `69a94d0` (31 suites, before `ContextMenuResync`). The count for the release
commit is still re-measured at release certification
([#122](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/122)), on both packaged
hosts. The UI smoke total has not been observed.

> [!IMPORTANT]
> Take these figures from an observed run, not from this page. They change
> whenever a suite is added, and a number quoted here without a run behind it is
> a claim rather than evidence. The assertion count above was observed at
> `15bd6c5`, on the embedded workbook built by `tools/Certify-Excel.cmd`, and
> applies to that commit only.

Four suites are new in `v1.2.3`:

```text
ContextMenuCoverage   right-click entry on every same-named bar, caption     #114 #88
ContextMenuResync     right-click entry and vanished lease restored before
                      the menu opens, owner only                             #113
StopWithoutOwnership  when a non-owner DP_Stop reports, and that it
                      touches nothing                                        #115
RibbonReset           start-or-repair decision and outcome-based success     #89
```

Two existing suites gained assertions in `v1.2.3`:

```text
MultiAreaWriteResult  D25 and D27 written through the selection path,
                      D26 between them untouched                           #182
DemoFastMode          grid button style (IsPrimary), placeholder and named
                      actions, rejected specifications (error 2162)        #183
```

Four suites are new in `v1.2.2`:

```text
Timer            live-clock registration identity, barrier, drains      #27
RibbonDemo       the demo-sheet toggle decision                         #64
DemoFastMode     the demo builder's fast-mode transaction               #52
LifecycleTransaction  startup rollback and shutdown cleanup             #50
```

Six suites were new in `v1.2.1`, each covering a defect that patch corrected:

```text
RuntimeAdmission        every public entry path under a foreign lease      #37
SettingsSaveResolution  the settings-panel keyboard-shortcut save path     #42
MultiAreaWriteResult    discontiguous results, both area orders            #21
WriteTechnicalFailure   results preserved across an unexpected failure     #21
WindowRecovery          the real form under an unrecoverable style failure #47
ErrorPreservation       the original error surviving handler cleanup       #48
```

> [!NOTE]
> Through `v1.2.0` the badge on this page read 16 suites. That figure was already
> stale when it was published: the runner ran 18 standard suites at the time, plus
> the optional UI smoke suite.

Both write to a `TST_DP_RESULTS` worksheet in the host workbook, one row per
assertion, and echo the same rows to the Immediate window. A `TST_DP_SCRATCH`
worksheet is created for the run and deleted afterwards.

### One-command run on Windows

`tools/Certify-Excel.cmd` (double click) builds a new workbook from the checked-out
commit, imports the `packaged-hosts` modules of `tools/vba-projects.json` in
order, compiles, runs `TST_DP_RunAll` (`-WithUISmoke` for the UI variant) and
writes an evidence folder next to the checkout: `certification.txt` (verdict,
commit, host and the summary line verbatim), `summary.json`, `results.tsv`,
`session.log` and the workbook. It needs **Trust access to the VBA project object
model**, which it reads and never changes; close other Excel work first. Pass
`-RepoRoot <folder>` to test another checkout, such as a pull request's
worktree. The repository's `tools/README.md` documents the parameters
([#196](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/196)). It covers compilation and
the regression pack, not the manual sections below.

### Reading the result

The last row is the verdict. Its shape, with the counts left as placeholders
because they depend on the commit and the run:

```text
INFO | Harness | Summary | State=PASS; Run=<n>; Passed=<n>; Failed=0; CleanupFailures=0
```

`State` is one of:

```text
PASS                the run started clean, passed, and tore down completely
FAIL                an assertion failed
FAIL_CLEANUP        assertions passed but teardown did not complete
INCOMPLETE_SKIPPED  a dispatched suite never returned
FAIL_DIRTY_START    the run began in an environment a previous run left behind
```

Only `PASS` is a pass. A run that ended early has **no summary line at all**, so
its absence is itself the verdict.

`FAIL_DIRTY_START` outranks the others, including assertion failures. A dirty
start does not make the report bad, it makes it untrustworthy — the failures may
belong to the environment the previous run left rather than to the code under
test. Restart Excel, delete any leftover `TST_DP_SCRATCH` worksheet, and run
again before reading anything else.

### If a run aborts

An aborted run leaves `Application.EnableEvents = False` and its worksheets
behind. The next run detects that before it changes anything and refuses, rather
than passing against an environment it did not establish.

Two independent signals are used, because they survive different kinds of abort:

```text
module state flag       an abort that left VBA module state intact
leftover TST_DP_SCRATCH an abort that cleared it, such as a project reset
```

A VBA project reset clears module state but does not remove worksheets, so the
worksheet is the signal that survives.

### The provider lease

The pack claims the one-provider lease during setup. That is deliberate: the
lease lives for the Excel process while the token proving ownership lives in VBA
module state, so re-importing a module strands a lease no project can release. A
regression run is a single-provider environment by definition.

If an interactive session refuses to start after a re-import, that is the same
cause — see `DP_ForceReleaseProviderLease` on [[Public API|Public-API]].

---

## 🚦 Smoke test

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-smoke-217346">
  <img alt="Duration" src="https://img.shields.io/badge/duration-short-brightgreen">
</p>

Run after every import or release build:

1. Open workbook
2. Run `DP_Start`
3. Select a date-formatted cell
4. Confirm in-grid icon appears or moves
5. Click icon or run `DP_Show`
6. Select a date
7. Confirm value is written to ActiveCell
8. Run `DP_Close`
9. Run `M_GridIcon_PurgeAll`
10. Save the workbook and confirm no visible disruption when AutoSave is enabled
11. Run `DP_Stop` and confirm no grid icon, menu entry or shortcut remains

---

## 🧭 Manager/event tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-manager_events-6f42c1">
  <img alt="Events" src="https://img.shields.io/badge/events-selection_save_print_close-blue">
</p>

Validate:

- selection change on eligible cells
- selection change on non-eligible cells
- sheet activation
- workbook activation/deactivation
- workbook before save
- workbook before print
- workbook before close
- Excel events disabled/re-enabled

Manual repair test:

```vb
Application.EnableEvents = False
DP_RepairRuntime
```

Expected result: events are re-enabled and the runtime is rebuilt — but only
after the cleanup transaction runs and proves clean. Repair never releases the
provider lease, and it refuses outright if this project cannot prove it owns the
session, so run this from the copy that started the runtime.

---

## 📅 Calendar grid tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-calendar_grid-217346">
  <img alt="Dates" src="https://img.shields.io/badge/dates-edge_cases-orange">
</p>

Test these dates:

```text
Today
Month end
Year end
Leap day
February 28 / 29
Outside-month leading day
Outside-month trailing day
Minimum supported year boundary
Maximum supported year boundary
```

Validate:

- correct day captions
- correct month/year header
- selected date highlight
- today highlight
- outside-month behavior
- weekend formatting
- keyboard movement across month boundaries

---

## ⚙️ Settings tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-settings-6f42c1">
  <img alt="Persistence" src="https://img.shields.io/badge/persistence-registry-blue">
</p>

For each setting:

1. Change value in settings panel
2. Save
3. Confirm immediate side effect where applicable
4. Close picker
5. Reopen picker
6. Confirm persisted value is loaded

Specific checks:

```text
First day: Sunday / Monday
Use local names: True / False
Live clock: Static / Live
Compact layout: Normal / Compact
Highlight weekends: True / False
Allow outside-month selection: True / False
Close after selection: True / False
Right-click menu: True / False
In-grid icon: True / False
Use WinAPI styling: True / False
```

---

## 🖱️ Entry point tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-entry_points-217346">
  <img alt="UI" src="https://img.shields.io/badge/UI-right_click_grid_keyboard-blue">
</p>

Validate all enabled entry points:

- right-click menu item opens picker
- grid icon opens picker
- `Ctrl + Shift + D` opens picker
- `DP_Show` opens picker
- `DP_Click` opens picker

Then disable the right-click entry and the in-grid icon. Confirm the keyboard
shortcut setting is **unchanged** — nothing re-enables it on the user's behalf.
Disable the shortcut too and confirm all three stay disabled across a save and
reload, which is the configuration `#42` made permissible.

---

## 🧹 Cleanup tests

<p align="left">
  <img alt="Test" src="https://img.shields.io/badge/test-cleanup-orange">
  <img alt="Artifacts" src="https://img.shields.io/badge/artifacts-no_stale_shapes-blue">
</p>

Before release, verify teardown through the supported path:

```vb
DP_Stop
```

Expected:

- no DatePicker form remains loaded
- no timer keeps firing
- no context menu duplicate remains
- shortcut is removed or reset
- no `DP_GridIcon` shapes remain in open workbooks
- the provider lease is released, so `DP_Start` can acquire it again
- manager can be restarted by `DP_Start`

> [!WARNING]
> Do not verify cleanup by calling the removal helpers individually and clearing
> `gDP_Manager`. That bypasses ownership verification, leaves the provider lease
> held for the rest of the Excel session, and skips the cleanup transaction
> entirely — so it tests a teardown path the product does not use, and passes
> while leaving the session in a state `DP_Stop` would have caught.
>
> See [[Workbook lifecycle|Workbook-Lifecycle]].

---

## 🎛️ Ribbon and demo-sheet tests

<p align="left">
  <img alt="Ribbon" src="https://img.shields.io/badge/test-Ribbon_callbacks-217346">
  <img alt="Demo" src="https://img.shields.io/badge/test-demo_toggle-blue">
</p>

When RibbonX is included, test:

1. Click **Show Picker** and confirm the picker opens or refreshes.
2. Click **Reset** and confirm runtime repair completes and the success message
   appears. The shipped Ribbon labels this button `Reset`, not `Repair Runtime`.
   On a copy that never started, Reset starts the runtime instead.
3. Click **Demo** on a workbook that has never shown it, and confirm the demo
   sheet is **built, shown and activated** by that first click.
4. Click **Demo** while the demo sheet is visible and confirm it becomes
   `xlSheetVeryHidden`.
5. Click **Demo** while the demo sheet is hidden and confirm it becomes visible
   and active.
6. Reopen the workbook and confirm the demo sheet starts very hidden.
7. Close the workbook and confirm close cleanup does not raise errors.
8. Confirm `Workbook_BeforeSave` does not hide the demo sheet when AutoSave is active.

> [!NOTE]
> Since `v1.2.3` a refused repair shows only the refusal, never a success
> message ([#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89)). A refusal notice followed by a success message is a
> failure.

---

## 🪟 Borderless drag tests

<p align="left">
  <img alt="Drag" src="https://img.shields.io/badge/test-borderless_drag-217346">
  <img alt="Surface" src="https://img.shields.io/badge/surface-header_banner-blue">
</p>

When borderless styling is enabled:

1. Open the picker.
2. Drag the passive header surface.
3. Confirm the form moves.
4. Click month/year captions and confirm they still open picker panels.
5. Click navigation arrows and confirm they still navigate.
6. Disable WinAPI styling and confirm the picker still works even if drag is unavailable.

---

## ✅ Demo workbook checklist

<p align="left">
  <img alt="Checklist" src="https://img.shields.io/badge/checklist-demo_workbook-brightgreen">
  <img alt="Audience" src="https://img.shields.io/badge/audience-GitHub_users-blue">
</p>

A good demo workbook should include:

- sample date cells
- blank but date-formatted cells
- non-date cells
- protected/edge-case sheet if relevant
- buttons for `DP_Start`, `DP_Show`, `DP_RepairRuntime`, `DP_Close`
- explanation of settings
- screenshots matching the README
- a cleanup button using `DP_Stop`, not the individual removal helpers
