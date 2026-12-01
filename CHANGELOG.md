# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- Initial public release
- Allowed values: `edit.setAllowedValues(x, y, values)` and `Spreadsheet#getAllowedValues(x, y)` restrict a cell to a list of values, shown as a filterable dropdown in `<spreadsheet-app>` and saved by `toJSON()`
- Pages: "Allowed values…" toolbar button to edit the allowed values of the selected cells (one per line), or remove them
- `<spreadsheet-app>` re-dispatches bubbling `beforeinput` and `input` events (`SpreadsheetInputEvent`) for every edit of its spreadsheet, including selecting an allowed value from the dropdown
- Allowed values: `edit.setAllowedValues()` sets a value not in the list to the first allowed value
- Allowed values: cells with allowed values show a down chevron (also while editing), and can only be emptied if `''` is one of the allowed values (shown as "(Empty)" in the dropdown)
- Pages: "Allow empty value" checkbox in the "Allowed values" dialog
- Modeled after HTML `beforeinput` and `input` events, every transaction (including undo and redo) dispatches `beforeinput` (`SpreadsheetInputEvent`, cancelable) before the changes are applied, then `input` (not cancelable) after the changes are applied and the undo history and selection are updated; calling `preventDefault()` on `beforeinput` prevents the transaction from being applied and keeps it out of the undo history, as if nothing had happened, also when called on the event re-dispatched by `<spreadsheet-app>` or the workbook
- `SpreadsheetInputEvent.inputType` is `'edit'`, `'historyUndo'` or `'historyRedo'`, similar to `InputEvent.inputType`
- `edit()` called in a `beforeinput` event listener joins the transaction: its callback sees the pending changes, its changes are added to `changes` of the same event (listeners called earlier will not know about them), applied and undone together; it throws if `preventDefault()` was already called, or if the event is for an undo or redo
- `edit()` called in an `input` event listener is a separate transaction, with its own events and undo history entry
- Pages: the "Lock" toggle is renamed to "Freeze panes", and frozen cells are protected by calling `preventDefault()` on the `beforeinput` event, which also cancels formatting, borders, and undo/redo of frozen cells
- `toCSV({ multiple: true })` serializes into multiple CSV files (`{ values, formattings, borders, allowedValues }`) of the same dimension: formattings as JSON (e.g. `{"bold":true,"italic":true}`), borders as `top` and/or `left` separated by a space (e.g. `top left`, right and bottom borders are the left and top borders of the neighboring cells) and allowed values as a JSON array (e.g. `["","abc",123,true]`); `Spreadsheet.fromCSV()` and `edit.loadCSV()` accept the same object
- Pages: "Save sheet" and "Save workbook" toolbar menus can save in "multiple CSV files" format (`<sheet>.csv`, `<sheet>.formattings.csv`, `<sheet>.borders.csv` and `<sheet>.allowedValues.csv` in a ZIP file), which can be opened back as a workbook
- `toCSV({ multiple: true })` also serializes merged cells into the `merges` file of the same dimension: the top-left cell is `<width>x<height>` (e.g. `2x2` for A1:B2) and other cells of the merged cell are `-`; `edit.loadCSV()` throws if merged cells are invalid or overlap with each other
- `edit.loadCSV()`, `edit.loadJSON()`, `Spreadsheet.fromCSV()` and `Spreadsheet.fromJSON()` clear values (and formattings) of hidden cells, i.e. cells of merged cells other than the top-left cell
- Pages: "multiple CSV files" format also saves and loads `<sheet>.merges.csv`
- `<spreadsheet-app>` accent color (active cell, selected range, selected headers, editor, and highlighted dropdown option) is configurable via the `--spreadsheet-accent-color` CSS custom property, defaults to `#0b57d0`
- `Spreadsheet#getUsedSize()` returns the size of the used area, from A1 to the last row and the last column with a value
- `undo()` and `redo()` never throw, they return `false` when called inside the `edit()` callback or a `beforeinput` event listener

### Changed

- Renamed `<worksheet-app>` to `<spreadsheet-app>`, and `Worksheet*` to `Spreadsheet*` (e.g. `Worksheet` to `Spreadsheet`, `WorksheetApp` to `SpreadsheetApp`, `WorksheetChangeEvent` to `SpreadsheetInputEvent`), including properties such as `SpreadsheetApp.spreadsheet` and `SpreadsheetInputEvent.spreadsheet`
- `edit.setFormattings()` takes the position first: `setFormattings(x, y, formattings)` or `setFormattings(x, y, width, height, updater)`, instead of `setFormattings(formattingsOrUpdater, x?, y?, width?, height?)`
- `edit.setValues()` takes the position first: `setValues(x, y, values)` or `setValues(x, y, width, height, updater)`, instead of `setValues(valuesOrUpdater, x?, y?, width?, height?)`
- `edit.setValues()` and `edit.setFormattings()` take the size of the range from the 2D array, which must have at least one row and one column, and all rows of the same length, otherwise a `TypeError` (jagged or not a 2D array) or `RangeError` (empty) is thrown
- `edit.setBorder()` takes the range as arguments: `setBorder(x, y, width, height, edges, value?)`, instead of `setBorder({ x?, y?, width?, height? }, edges, value?)`; pass `Infinity` as `width`/`height` to span to the end of the rows/columns, `x`/`y` can be `undefined` only when `width`/`height` is `Infinity`
- `width` and `height` must be integers >= 1 in `getValues()`, `getFormattings()`, `getMerges()`, `edit.setValues()`, `edit.setFormattings()`, `edit.setBorder()` and `edit.mergeCells()`, otherwise a `RangeError` is thrown; `getValues()` and `getFormattings()` no longer return an empty array for an empty range
- `<spreadsheet-app>`: Ctrl+End jumps to the last used row and column (Ctrl+Shift+End selects up to it), instead of the last cell of the spreadsheet
- `<spreadsheet-app>`: copy and cut only include cells up to the last used row and column, e.g. after Ctrl+A

### Removed

- The `change` event is no longer dispatched, use `beforeinput` or `input` (`SpreadsheetInputEvent`, replacing `SpreadsheetChangeEvent`) instead
- `SpreadsheetChangeEvent.undo`, call `preventDefault()` on `beforeinput` to cancel the transaction instead
- `edit()` no longer returns an undo object (and `SpreadsheetUndo`/`SpreadsheetRedo` are no longer exported), use `Spreadsheet#undo()` and `Spreadsheet#redo()` instead

### Fixed

- The native `beforeinput`, `input` and `change` events of the internal cell editor no longer leak out of `<spreadsheet-app>` (it only fired when more than one character was typed)
- Entering edit mode (e.g. F2) no longer shifts the cell content down by 1px, or to the vertical center of a merged cell
- Pages: selecting all cells (Ctrl+A) no longer takes seconds, the toolbar only checks cells up to the last used row and column
- `<spreadsheet-app>`: clearing a large selection (e.g. Ctrl+A, then Delete) is faster, cells after the last used row and column are skipped
