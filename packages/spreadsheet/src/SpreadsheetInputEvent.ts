import type { Spreadsheet, SpreadsheetChange } from './Spreadsheet.ts';

/** What caused the changes, similar to `InputEvent.inputType`. */
type SpreadsheetInputType = 'edit' | 'historyRedo' | 'historyUndo';

/**
 * Dispatched as `beforeinput` and `input` once per `Spreadsheet#edit()` transaction (and per undo or redo), with all of
 * its changes in order, similar to `InputEvent`.
 *
 * `beforeinput` is dispatched before the changes are applied: the spreadsheet is still as it was. It is cancelable:
 * calling `preventDefault()` prevents the changes from being applied, as if nothing had happened. Calling `edit()` in a
 * `beforeinput` listener of an edit adds its changes to the same transaction and to `changes`. Listeners called
 * earlier will not know about them.
 *
 * `input` is dispatched after the changes are applied, it is not cancelable.
 */
class SpreadsheetInputEvent extends Event {
  readonly changes: readonly SpreadsheetChange[];
  readonly inputType: SpreadsheetInputType;
  /** `true` if the transaction loaded CSV or JSON, which is not undoable. */
  readonly load: boolean;
  readonly spreadsheet: Spreadsheet;

  constructor(
    type: string,
    {
      bubbles,
      cancelable,
      changes,
      inputType,
      load,
      spreadsheet
    }: {
      bubbles?: boolean | undefined;
      cancelable?: boolean | undefined;
      changes: readonly SpreadsheetChange[];
      inputType: SpreadsheetInputType;
      load: boolean;
      spreadsheet: Spreadsheet;
    }
  ) {
    super(type, { bubbles: !!bubbles, cancelable: !!cancelable });

    this.changes = changes;
    this.inputType = inputType;
    this.load = load;
    this.spreadsheet = spreadsheet;
  }
}

export { SpreadsheetInputEvent, type SpreadsheetInputType };
