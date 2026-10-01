# Wiki Update Notes

> **Applies to:** `v1.2.3` &nbsp;·&nbsp; **Reviewed commit:** [`69a94d0`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/69a94d0a00d35f33bcb0ace7ca98a6b6399d94f2) (targeted update); full review at [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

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
- **Regression figures** (`Testing-and-Demo-Guide`): 31 suites and 911
  assertions, observed at `69a94d0` on the embedded workbook, with the three new
  suites listed. The UI smoke total was not observed and is not quoted.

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
