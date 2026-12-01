import type { SpreadsheetChangeEvent } from '../SpreadsheetChangeEvent.ts';

/**
 * Callbacks of a spreadsheet, called after the changes of a `change` event that was not canceled are applied.
 * `isEdit` is `false` for undo and redo.
 */
const changeCommitted = new WeakMap<EventTarget, Set<(event: SpreadsheetChangeEvent, isEdit: boolean) => void>>();

export default changeCommitted;
