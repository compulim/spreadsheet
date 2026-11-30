import type { Worksheet, WorksheetChange, WorksheetUndo } from './Worksheet.ts';

/**
 * Dispatched once per `Worksheet#edit()` transaction, with all of its changes in order.
 *
 * Cancelable: calling `preventDefault()` reverts the changes, as if nothing had happened.
 */
class WorksheetChangeEvent extends Event {
  readonly changes: readonly WorksheetChange[];
  /** `true` if the transaction loaded CSV, which is not meant to be undoable. */
  readonly load: boolean;
  /** Undoes the transaction, `undefined` if the event is from an undo or redo. */
  readonly undo: WorksheetUndo | undefined;
  readonly worksheet: Worksheet;

  constructor(
    type: string,
    {
      bubbles,
      cancelable = true,
      changes,
      load,
      undo,
      worksheet
    }: {
      bubbles?: boolean | undefined;
      cancelable?: boolean | undefined;
      changes: readonly WorksheetChange[];
      load: boolean;
      undo?: WorksheetUndo | undefined;
      worksheet: Worksheet;
    }
  ) {
    super(type, { bubbles: !!bubbles, cancelable: !!cancelable });

    this.changes = changes;
    this.load = load;
    this.undo = undo;
    this.worksheet = worksheet;
  }
}

export { WorksheetChangeEvent };
