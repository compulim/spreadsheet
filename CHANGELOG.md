# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- Initial public release
- Allowed values: `edit.setAllowedValues(x, y, values)` and `Worksheet#getAllowedValues(x, y)` restrict a cell to a list of values, shown as a filterable dropdown in `<worksheet-app>` and saved by `toJSON()`
- Pages: "Allowed values…" toolbar button to edit the allowed values of the selected cells (one per line), or remove them
- `<worksheet-app>` dispatches a bubbling `change` event (`WorksheetChangeEvent`) for every edit of its worksheet, including selecting an allowed value from the dropdown

### Fixed

- The native `change` event of the internal cell editor no longer leaks out of `<worksheet-app>` (it only fired when more than one character was typed)
