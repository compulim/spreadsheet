import type { SpreadsheetUndo } from '../Spreadsheet.ts';

/**
 * For the `change` event of a transaction made with `edit(callback, { mergePreviousUndo: true })`, merges the undo of
 * the transaction with the previous undo. Returns `undefined` if they cannot be merged.
 */
const changeEventMergeUndo = new WeakMap<Event, (previousUndo: SpreadsheetUndo) => SpreadsheetUndo | undefined>();

export default changeEventMergeUndo;
