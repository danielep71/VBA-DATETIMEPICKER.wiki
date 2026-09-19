# Wiki Update Notes

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

Updated for the latest DatePicker integration model.

## v1.2.2 — contracts, ownership and transactions

Updated:

- `Public-API.md`: diagnostic address caps are per write operation and per
  outcome category, and the truncation sentinel inside the address fields is
  gone (#51); grid-icon ownership marker grammar (#53); bounded live-clock
  delivery window and the health-only bridge (#27); transactional shutdown and
  the fresh-versus-repeated startup asymmetry (#50)
- `Testing-and-Demo-Guide.md`: 28 standard suites / 29 with UI smoke, figures
  taken from an observed run rather than quoted from the page, and the harness
  dependency on `M_DEMO_BUILDER.bas`
- `Ribbon-Integration.md` and `Demo-Sheet-Lifecycle.md`: the demo toggle decides
  from the state captured before the sheet is ensured (#64)
- `Installation-and-Import.md`: the demo modules are required to compile, not
  optional (#86)
- `In-Grid-Icon-Context-Menu-and-Keyboard.md`: the hand-rolled shutdown recipe is
  replaced by `DP_Stop`, which it had contradicted since #17
- `Workbook-Lifecycle.md`: shutdown as a transaction, lease released last and
  only on proven-clean cleanup

## v1.1.0 — add-in distribution and lifecycle API

Added:

- `Installation-and-Import.md`: prebuilt `.xlam` add-in install path
- `Public-API.md`: `DP_Preload` and `DP_Hide` entries
- `UserForm-UI-Layer.md`: day-grid index map and fast repaint path

Updated:

- `Release-Checklist.md`: `.xlam` build/attach steps, `.gitignore`/`dist` hygiene, and a docs-sync step
- Public API surface: `DP_Preload` (warm the form) and `DP_Hide` (keep it loaded for fast reuse)

## Added

- `Ribbon-Integration.md`
- `Borderless-Drag-and-WinAPI.md`
- `Demo-Sheet-Lifecycle.md`

## Updated themes

- Ribbon callbacks: `Ribbon_ShowPicker`, `Ribbon_Reset`, `Ribbon_Demo`
- default keyboard shortcut: `Ctrl + Shift + D`
- borderless form drag via custom passive header surface
- demo sheet toggle behavior
- demo sheet hidden on open and close
- no demo hiding on save because of AutoSave
