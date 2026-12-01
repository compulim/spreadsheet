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
- The `change` event (`SpreadsheetChangeEvent`) is dispatched before the changes are applied, and is cancelable: calling `preventDefault()` prevents the transaction (including undo and redo) from being applied and keeps it out of the undo history, as if nothing had happened, also when called on the event re-dispatched by `<spreadsheet-app>` or the workbook
- Pages: the "Lock" toggle is renamed to "Freeze panes", and frozen cells are protected by calling `preventDefault()` on the `change` event, which also cancels formatting, borders, and undo/redo of frozen cells
- `toCSV({ multiple: true })` serializes into multiple CSV files (`{ values, formattings, borders, allowedValues }`) of the same dimension: formattings as JSON (e.g. `{"bold":true,"italic":true}`), borders as `top` and/or `left` separated by a space (e.g. `top left`, right and bottom borders are the left and top borders of the neighboring cells) and allowed values as a JSON array (e.g. `["","abc",123,true]`); `Spreadsheet.fromCSV()` and `edit.loadCSV()` accept the same object
- Pages: "Save sheet" and "Save workbook" toolbar menus can save in "multiple CSV files" format (`<sheet>.csv`, `<sheet>.formattings.csv`, `<sheet>.borders.csv` and `<sheet>.allowedValues.csv` in a ZIP file), which can be opened back as a workbook
- `toCSV({ multiple: true })` also serializes merged cells into the `merges` file of the same dimension: the top-left cell is `<width>x<height>` (e.g. `2x2` for A1:B2) and other cells of the merged cell are `-`; `edit.loadCSV()` throws if merged cells are invalid or overlap with each other
- `edit.loadCSV()`, `edit.loadJSON()`, `Spreadsheet.fromCSV()` and `Spreadsheet.fromJSON()` clear values (and formattings) of hidden cells, i.e. cells of merged cells other than the top-left cell
- Pages: "multiple CSV files" format also saves and loads `<sheet>.merges.csv`
- `<spreadsheet-app>` accent color (active cell, selected range, selected headers, editor, and highlighted dropdown option) is configurable via the `--spreadsheet-accent-color` CSS custom property, defaults to `#0b57d0`
- `Spreadsheet#getUsedSize()` returns the size of the used area, from A1 to the last row and the last column with a value
- `edit()` called in a `change` event listener is queued and runs after the event, as a separate transaction with its own `change` event; it throws if listeners keep calling it for more than 100 events in a row (likely an infinite loop)
- `undo()` and `redo()` never throw, they return `false` when called inside the `edit()` callback or a `change` event listener
- `edit(callback, { mergePreviousUndo: true })` merges the transaction with the previous one in the undo history, so `undo()` and `redo()` revert and re-apply them together

### Changed

- Renamed `<worksheet-app>` to `<spreadsheet-app>`, and `Worksheet*` to `Spreadsheet*` (e.g. `Worksheet` to `Spreadsheet`, `WorksheetApp` to `SpreadsheetApp`, `WorksheetChangeEvent` to `SpreadsheetChangeEvent`), including properties such as `SpreadsheetApp.spreadsheet` and `SpreadsheetChangeEvent.spreadsheet`
- `edit.setFormattings()` takes the position first: `setFormattings(x, y, formattings)` or `setFormattings(x, y, width, height, updater)`, instead of `setFormattings(formattingsOrUpdater, x?, y?, width?, height?)`
- `edit.setValues()` takes the position first: `setValues(x, y, values)` or `setValues(x, y, width, height, updater)`, instead of `setValues(valuesOrUpdater, x?, y?, width?, height?)`
- `edit.setValues()` and `edit.setFormattings()` take the size of the range from the 2D array, which must have at least one row and one column, and all rows of the same length, otherwise a `TypeError` (jagged or not a 2D array) or `RangeError` (empty) is thrown
- `edit.setBorder()` takes the range as arguments: `setBorder(x, y, width, height, edges, value?)`, instead of `setBorder({ x?, y?, width?, height? }, edges, value?)`; pass `Infinity` as `width`/`height` to span to the end of the rows/columns, `x`/`y` can be `undefined` only when `width`/`height` is `Infinity`
- `width` and `height` must be integers >= 1 in `getValues()`, `getFormattings()`, `getMerges()`, `edit.setValues()`, `edit.setFormattings()`, `edit.setBorder()` and `edit.mergeCells()`, otherwise a `RangeError` is thrown; `getValues()` and `getFormattings()` no longer return an empty array for an empty range
- `<spreadsheet-app>`: Ctrl+End jumps to the last used row and column (Ctrl+Shift+End selects up to it), instead of the last cell of the spreadsheet
- `<spreadsheet-app>`: copy and cut only include cells up to the last used row and column, e.g. after Ctrl+A

### Removed

- `SpreadsheetChangeEvent.undo`, call `preventDefault()` to cancel the transaction instead
- `edit()` no longer returns an undo object (and `SpreadsheetUndo`/`SpreadsheetRedo` are no longer exported), use `Spreadsheet#undo()` and `Spreadsheet#redo()` instead

### Fixed

- The native `change` event of the internal cell editor no longer leaks out of `<spreadsheet-app>` (it only fired when more than one character was typed)
- Entering edit mode (e.g. F2) no longer shifts the cell content down by 1px, or to the vertical center of a merged cell
- Pages: selecting all cells (Ctrl+A) no longer takes seconds, the toolbar only checks cells up to the last used row and column
- `<spreadsheet-app>`: clearing a large selection (e.g. Ctrl+A, then Delete) is faster, cells after the last used row and column are skipped
