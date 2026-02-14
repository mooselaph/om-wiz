# Changelog

## 2026-02-14

### Added
- Functional `Overview` workflow with manual date-range loading and explicit `Load Data` action.
- Overview loaded-range status display and enhanced MongoDB load toasts with date/range and row counts.
- Overview search and designation checkbox filters (`All`, `Kitchen`, `Bar`, `Dining & Maintenance`).
- Sticky table headers and table-only scrolling behavior for both `Daily Inventory` and `Overview`.
- Excel export support for template-based, multi-sheet output using `exceljs`.
- Opening-form export option (today only) to modify export behavior.

### Changed
- Sidebar/content scrolling behavior updated so sidebar stays steady while content/table scrolls.
- Overview aggregation logic updated to use start-date `Begin Count`, range sums for movement columns, and end-date `End Count`.
- Numeric display and export formatting updated to consistently use fraction output.
- Export sorting updated per designation category order, including `Champanges & Wines` as Bar’s final category.
- Export flow now preserves template formatting, writes date to `G4`, writes rows from `A6`, applies borders to exported data cells, and shows success toast after export.

### Fixed
- Date-range loading bug in backend caused by timezone drift for range queries.
- `Trans In`, `Spoilage`, and `Usage` blank display behavior when values are zero.

### Project
- Added `frontend/public/daily-inventory-template.xlsx` as the active export template source.
