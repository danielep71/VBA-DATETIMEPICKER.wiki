# Wiki Update Notes

> **Applies to:** `v1.2.0` &nbsp;·&nbsp; **Reviewed commit:** [`6435c91`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/6435c9170f1707a6269f2e307d158a0faf0cae21)

Updated for the latest DatePicker integration model.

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
