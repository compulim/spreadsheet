import type { SpreadsheetUndo } from '../Spreadsheet.ts';

/**
 * Undo of the transaction dispatching the `change` event. Events from an undo or redo have no entry.
 */
const changeEventUndo = new WeakMap<Event, SpreadsheetUndo>();

export default changeEventUndo;
