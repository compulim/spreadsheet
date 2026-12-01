import type { Spreadsheet, SpreadsheetChange } from './Spreadsheet.ts';

/**
 * Dispatched once per `Spreadsheet#edit()` transaction, with all of its changes in order.
 *
 * Cancelable: calling `preventDefault()` reverts the changes, as if nothing had happened.
 */
class SpreadsheetChangeEvent extends Event {
  readonly changes: readonly SpreadsheetChange[];
  /** `true` if the transaction loaded CSV, which is not meant to be undoable. */
  readonly load: boolean;
  readonly spreadsheet: Spreadsheet;

  constructor(
    type: string,
    {
      bubbles,
      cancelable = true,
      changes,
      load,
      spreadsheet
    }: {
      bubbles?: boolean | undefined;
      cancelable?: boolean | undefined;
      changes: readonly SpreadsheetChange[];
      load: boolean;
      spreadsheet: Spreadsheet;
    }
  ) {
    super(type, { bubbles: !!bubbles, cancelable: !!cancelable });

    this.changes = changes;
    this.load = load;
    this.spreadsheet = spreadsheet;
  }
}

export { SpreadsheetChangeEvent };
