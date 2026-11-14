# Wiki Update Notes

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) (targeted update); source alignment at [`7c54f9b`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/7c54f9b2720e3204411251f406936bb86a596e46); full review at [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

This page records what changed in the wiki, by release. Component changes are in
the repository
[`CHANGELOG.md`](https://github.com/danielep71/VBA-DATETIMEPICKER/blob/main/CHANGELOG.md).

## v1.2.3 — one caption, the Ribbon source as shipped, truthful Reset

A **targeted** update, not a full review: only the sections below were checked,
against `69a94d0`. Each changed page's header says so, and keeps `029d3d4` as the
review point for the rest of the page.

- **Caption** ([#88](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/88)). The component now shows
  **Date / Time Picker** on every surface. The four-spelling notes were replaced
  (`In-Grid-Icon-Context-Menu-and-Keyboard`, `UserForm-UI-Layer`,
  `Customization-and-Theming`) and the Ribbon XML quotes the new label
  (`Ribbon-Integration`).
- **Ribbon source** ([#90](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/90)). Every release shipped
  `customUI/customUI.xml` in the Office 2007 format; the repository had tracked
  an Office 2010 `customUI14.xml` that no release packaged. Pages now name
  `customUI.xml`, show the 2006/01 namespace, and give the `src/ribbon/` →
  `customUI/` mapping including `_rels` and `images` (`Ribbon-Integration`,
  `Installation-and-Import`, `Getting-Started`, `Settings-and-Configuration`,
  `Troubleshooting`, `Demo-Sheet-Lifecycle`).
- **Ribbon Reset** ([#89](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/89)). The warnings that Reset reports
  success after a refused repair were replaced by the corrected behavior, plus
  the start-when-the-lease-is-free path (`Ribbon-Integration`,
  `In-Grid-Icon-Context-Menu-and-Keyboard`, `Testing-and-Demo-Guide`,
  `Public-API`).
- **Right-click coverage** ([#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114)). The context-menu page
  notes registration on every `Cell` / `List Range Popup` bar, so the entry
  appears in Page Layout view.
- **Regression figures** (`Testing-and-Demo-Guide`): 911 assertions, observed
  at `69a94d0` on the embedded workbook when the standard pack had 31 suites. The
  UI smoke total was not observed and is not quoted. Corrected below for the
  suite added after that commit.

### Source alignment ([#177](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/177))

A second targeted pass, checked against `7c54f9b` on `release/v1.2.3`. Each
changed page carries a dated note naming that commit; no runtime tests are
claimed.

- **Lost right-click entry and lease** ([#113](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/113)). No page covered it.
  The manager's `SheetBeforeRightClick` handler, which restores a missing entry
  and lets the token holder reclaim a vanished lease, is now described
  (`Manager-and-Events`, `Architecture`, `In-Grid-Icon-Context-Menu-and-Keyboard`),
  and so is the matching `DP_Stop` reclaim path (`Public-API`,
  `Installation-and-Import`).
- **Keyboard shortcut default.** Several pages said `Ctrl + Shift + D` is bound
  only when explicitly enabled. It is on by default
  (`DP_DEFAULT_ENABLE_KEYBOARD = True`); the pages now say so and show how to
  turn it off with `M_Settings_SetEnableKeyboardShortcut False`, since the
  settings panel has no checkbox (`Settings-and-Configuration`,
  `Keyboard-and-Interaction-Model`, `In-Grid-Icon-Context-Menu-and-Keyboard`,
  `Installation-and-Import`, `Troubleshooting`, `Getting-Started`).
- **Open routing.** The shortcut is bound to `DP_OpenForActiveCell` and the
  Ribbon calls `Ribbon_ShowPicker` → `DP_Show`; neither goes through `DP_Click`
  (`Architecture`, `Getting-Started`, `Public-API`). `DP_Click` is described as
  the public UI callback it is, not as primary API (`Customization-and-Theming`,
  `Public-API`; [#25](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/25)).
- **Ribbon Reset** described as repair-only on three pages; it starts the
  runtime with `DP_Start` when no provider holds the lease (`Ribbon-Integration`,
  `Manager-and-Events`, `In-Grid-Icon-Context-Menu-and-Keyboard`).
- **Regression figures** (`Testing-and-Demo-Guide`): the current source has 32
  standard suites plus UI smoke; four suites are new in `v1.2.3`, including
  `ContextMenuResync`. The 911 figure is scoped to `69a94d0`; the count for the
  release commit is re-measured at release certification
  ([#122](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/122)). The
  example summary line no longer carries a figure.
- **Settings sections.** The registry sections (`Display`, `Behavior`,
  `Features`, `Advanced`) and the panel tabs (Display, Behavior, Integration)
  were conflated; clock and size mode are stored under `Behavior`
  (`Settings-and-Configuration`).
- **Smaller corrections:** the footer button is **Time**, not Now; the asset
  name pattern is `DATETIMEPICKER.vX.Y.Z.xlam` (`v1.2.2` current); the
  `src/` → `demo/` compile dependency was introduced during the `v1.2.0` cycle,
  not before it; the repository tree gains `NOTICE`, the two `docs/` detail
  files, `tools/`, `pyproject.toml`, `index.html` and `.nojekyll`, and `VERSION`
  is the authoritative current version; a dangling "Option 1" reference was
  fixed. Page stamps now list
  [#114](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/114) with the
  other `v1.2.3` issues.

### Follow-up alignment (2026-11-14)

Checked against [`15bd6c5`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/15bd6c5b7fcb0bad244211875caefa29f8c4f42e) on `release/v1.2.3`.

- **Provider-lease boundary** (`Installation-and-Import`): `v1.2.0` checked the
  lease only in `DP_Start`; every entry path checks it from `v1.2.1`, so copies
  that share an Excel session should all be `v1.2.1` or later
  ([#193](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/193)).
- **Testing** (`Testing-and-Demo-Guide`): the one-command run
  `tools/Certify-Excel.cmd` ([#196](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/196));
  the latest observed count, 946 at `15bd6c5`; the assertions added to
  `MultiAreaWriteResult` ([#182](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/182)) and
  `DemoFastMode` ([#183](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/183)); and the
  demo-builder symbols the harness now uses.

## v1.2.2 — contracts, ownership, and a full source-verified review

Every page was read top to bottom against `029d3d4` and each factual claim
checked against source, rather than scanned for known problems. That distinction
matters: an earlier targeted pass over the same pages missed several defects that
only the full read found, and a patched page is indistinguishable from a reviewed
one once committed.

### Claims that were wrong

- **Address caps** described as per target area with a trailing ellipsis inside
  the structured fields. Both changed in `#51`; a consumer written against the
  old text would still be stripping a marker that no longer appears
  (`Public-API`).
- **Regression figures** published as 24 suites and 431 assertions against an
  actual 28 and 879 (`Testing-and-Demo-Guide`).
- **The demo toggle** described in its pre-`#64` two-state form on nine
  different pages.
- **Hand-rolled teardown** — clearing `gDP_Manager` and calling the removal
  helpers directly — taught on five pages, including as a copy-ready admin macro
  and as a release-gate verification step. It bypasses ownership verification,
  strands the provider lease and declares cleanup successful without checking.
- **`DP_RepairRuntime` recommended where it cannot work**: after a VBA reset, a
  module re-import, or a completed `BeforeClose`. It verifies ownership and
  refuses in all three.
- **`M_Picker_EnsureManager`** documented with an `EventsDisabledByCaller`
  parameter that no longer exists.
- **A `Private` routine** documented as public API on two pages
  (`DP_DemoSheet_GetSafeVisibleSheet`).
- **The published asset name**, wrong on four pages.
- **The Ribbon button label** given as `Repair Runtime`; it is `Reset`.
- **An import order that does not compile**, and a "minimum source files" list
  omitting both demo modules.
- **The repository structure** missing seven entries added since `v1.2.0`.

### Contracts now documented

- Grid-icon ownership marker grammar, including the exact `v1` token pattern and
  fail-closed behaviour (`#53`)
- Live-clock registration identity, the 30-second delivery window, the
  unresolved-registration barrier and its three drains, and the health-only
  bridge (`#27`)
- Transactional shutdown and repair, lease released last and only on
  proven-clean cleanup, and the fresh-versus-repeated startup asymmetry (`#50`)
- Demo fast mode, including that a built sheet is still a failed operation when
  Application state could not be restored (`#52`)
- The three-state demo toggle and why state must be captured before the sheet is
  ensured (`#64`)
- Operation-level, per-category address budgets (`#51`)

### Defects found in source while reviewing

- Four different user-facing spellings of the component's name (`#88`)
- `Ribbon_Reset` reports success when repair refused (`#89`)
- `Ribbon_HideDemo` is `Public` and bound to nothing in the shipped Ribbon
  (`#25`)
- `src/` does not compile without `demo/` (`#86`)

### Structural

- `Release-Checklist` reduced from a second release procedure to a pointer. The
  wiki cannot be updated atomically with a pull request, so a duplicated
  procedure drifts and the copy people read is the wrong one.
- `Home` stripped of internal QA bookkeeping and maintainer instructions.
- Stale work items removed — several pages still instructed readers to remove
  code that had already been removed.

## v1.2.0 — Ribbon, drag and demo sheet

Added:

- `Ribbon-Integration.md`
- `Borderless-Drag-and-WinAPI.md`
- `Demo-Sheet-Lifecycle.md`

Themes introduced in this release:

- Ribbon callbacks: `Ribbon_ShowPicker`, `Ribbon_Reset`, `Ribbon_Demo`
- default keyboard shortcut: `Ctrl + Shift + D`
- borderless form drag via a custom passive header surface
- demo sheet toggle behaviour
- demo sheet hidden on open and close
- no demo hiding on save, because of AutoSave

## v1.1.0 — add-in distribution and lifecycle API

Added:

- `Installation-and-Import.md`: prebuilt `.xlam` add-in install path
- `Public-API.md`: `DP_Preload` and `DP_Hide` entries
- `UserForm-UI-Layer.md`: day-grid index map and fast repaint path

Updated:

- `Release-Checklist.md`: `.xlam` build/attach steps, `.gitignore`/`dist` hygiene, and a docs-sync step
- Public API surface: `DP_Preload` (warm the form) and `DP_Hide` (keep it loaded for fast reuse)
