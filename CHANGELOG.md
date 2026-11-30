# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- Initial public release
- Allowed values: `edit.setAllowedValues(x, y, values)` and `Spreadsheet#getAllowedValues(x, y)` restrict a cell to a list of values, shown as a filterable dropdown in `<spreadsheet-app>` and saved by `toJSON()`
- Pages: "Allowed values…" toolbar button to edit the allowed values of the selected cells (one per line), or remove them
- `<spreadsheet-app>` dispatches a bubbling `change` event (`SpreadsheetChangeEvent`) for every edit of its spreadsheet, including selecting an allowed value from the dropdown
- Allowed values: `edit.setAllowedValues()` sets a value not in the list to the first allowed value
- Allowed values: cells with allowed values show a down chevron (also while editing), and can only be emptied if `''` is one of the allowed values (shown as "(Empty)" in the dropdown)
- Pages: "Allow empty value" checkbox in the "Allowed values" dialog
- The `change` event (`SpreadsheetChangeEvent`) is cancelable: calling `preventDefault()` reverts the transaction (including undo and redo) and keeps it out of the undo history, as if nothing had happened, also when called on the event re-dispatched by `<spreadsheet-app>` or the workbook
- Pages: the "Lock" toggle is renamed to "Freeze panes", and frozen cells are protected by calling `preventDefault()` on the `change` event, which also cancels formatting, borders, and undo/redo of frozen cells
- `<spreadsheet-app>` accent color (active cell, selected range, selected headers, editor, and highlighted dropdown option) is configurable via the `--spreadsheet-accent-color` CSS custom property, defaults to `#0b57d0`

### Changed

- Renamed `<worksheet-app>` to `<spreadsheet-app>`, and `Worksheet*` to `Spreadsheet*` (e.g. `Worksheet` to `Spreadsheet`, `WorksheetApp` to `SpreadsheetApp`, `WorksheetChangeEvent` to `SpreadsheetChangeEvent`), including properties such as `SpreadsheetApp.spreadsheet` and `SpreadsheetChangeEvent.spreadsheet`
- `edit.setFormattings()` takes the position first and requires the size of the range: `setFormattings(x, y, formattingsOrUpdater, width, height)`, instead of `setFormattings(formattingsOrUpdater, x?, y?, width?, height?)`; formattings outside of the range are ignored
- `edit.setValues()` takes the range first: `setValues(x, y, width, height, valuesOrUpdater)`, instead of `setValues(valuesOrUpdater, x?, y?, width?, height?)`; `width` and `height` are required and values outside of the range are ignored
- `edit.setBorder()` takes the range as arguments: `setBorder(x, y, width, height, edges, value?)`, instead of `setBorder({ x?, y?, width?, height? }, edges, value?)`; pass `undefined` to span whole rows or columns
- `width` and `height` must be integers >= 1 in `getValues()`, `getFormattings()`, `getMerges()`, `edit.setValues()`, `edit.setFormattings()`, `edit.setBorder()` and `edit.mergeCells()`, otherwise a `RangeError` is thrown; `getValues()` and `getFormattings()` no longer return an empty array for an empty range

### Removed

- `SpreadsheetChangeEvent.undo`, call `preventDefault()` to cancel the transaction instead

### Fixed

- The native `change` event of the internal cell editor no longer leaks out of `<spreadsheet-app>` (it only fired when more than one character was typed)
- Entering edit mode (e.g. F2) no longer shifts the cell content down by 1px, or to the vertical center of a merged cell
