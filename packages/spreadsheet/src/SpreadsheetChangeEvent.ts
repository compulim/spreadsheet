import type { Spreadsheet, SpreadsheetChange, SpreadsheetTransaction } from './Spreadsheet.ts';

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
  /**
   * Edits more cells in the same transaction, only usable while the event is being dispatched. New changes are
   * appended to `changes`, reverted by `preventDefault()` and undone together with the transaction.
   *
   * ```js
   * spreadsheet.addEventListener('change', event => event.transaction.setValues(1, 1, [['abc']]));
   * ```
   *
   * Listeners which were already called (e.g. the listener immediately before the current one) are not notified of
   * the new changes. They only see them if they keep the `changes` array and read it again later.
   *
   * Throws if `preventDefault()` has already been called (e.g. by the listener immediately before the current one), as
   * the transaction is aborted. Also throws on the `change` event of an undo or redo, which cannot be edited.
   */
  readonly transaction: SpreadsheetTransaction;

  constructor(
    type: string,
    {
      bubbles,
      cancelable = true,
      changes,
      load,
      spreadsheet,
      transaction
    }: {
      bubbles?: boolean | undefined;
      cancelable?: boolean | undefined;
      changes: readonly SpreadsheetChange[];
      load: boolean;
      spreadsheet: Spreadsheet;
      transaction: SpreadsheetTransaction;
    }
  ) {
    super(type, { bubbles: !!bubbles, cancelable: !!cancelable });

    this.changes = changes;
    this.load = load;
    this.spreadsheet = spreadsheet;
    this.transaction = Object.freeze(
      Object.fromEntries(
        Object.entries(transaction).map(([name, fn]) => [
          name,
          (...args: unknown[]) => {
            if (this.defaultPrevented) {
              throw new Error('The transaction was aborted by preventDefault().');
            }

            return (fn as Function)(...args);
          }
        ])
      )
    ) as SpreadsheetTransaction;
  }
}

export { SpreadsheetChangeEvent };
