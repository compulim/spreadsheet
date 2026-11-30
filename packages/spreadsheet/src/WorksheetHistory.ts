import type { Worksheet, WorksheetRedo, WorksheetUndo } from './Worksheet.ts';
import type { WorksheetChangeEvent } from './WorksheetChangeEvent.ts';

/**
 * Undo/redo history of a `Worksheet`. It remembers the `undo()` objects of `edit()` transactions (from the `change`
 * event) and the `redo()` objects returned by undoing them. Loading from CSV clears the history. Canceled `change`
 * events (`preventDefault()`) are ignored.
 */
class WorksheetHistory {
  #undoStack: WorksheetUndo[] = [];

  #redoStack: WorksheetRedo[] = [];

  /**
   * `change` events received but not processed yet. Other listeners may still cancel the event while it is being
   * dispatched, so it is only processed afterward, when the history is used or on the next `change` event.
   */
  #pending: WorksheetChangeEvent[] = [];

  #worksheet: Worksheet;

  constructor(worksheet: Worksheet) {
    this.#worksheet = worksheet;

    worksheet.addEventListener('change', event => {
      this.#flush();
      this.#pending.push(event as WorksheetChangeEvent);
    });
  }

  #flush(): void {
    const pending = this.#pending;

    this.#pending = [];

    for (const { defaultPrevented, load, undo } of pending) {
      if (defaultPrevented) {
        continue;
      } else if (load) {
        this.#undoStack = [];
        this.#redoStack = [];
      } else if (undo) {
        this.#undoStack.push(undo);
        this.#redoStack = [];
      }
    }
  }

  /** Whether `undo()` has anything to revert. */
  get canUndo(): boolean {
    this.#flush();

    return this.#undoStack.length > 0;
  }

  /** Whether `redo()` has anything to re-apply. */
  get canRedo(): boolean {
    this.#flush();

    return this.#redoStack.length > 0;
  }

  /** Clears the undo and redo stacks. */
  clear(): void {
    this.#pending = [];
    this.#undoStack = [];
    this.#redoStack = [];
  }

  /**
   * Reverts the last transaction.
   *
   * @returns `false` if there is nothing to undo or the `change` event was canceled.
   */
  undo(): boolean {
    this.#flush();

    const entry = this.#undoStack.at(-1);

    if (!entry) {
      return false;
    }

    const { version } = this.#worksheet;
    const redo = entry.undo();

    // Every transaction in the history has changes, the version is unchanged only if the `change` event was canceled.
    if (this.#worksheet.version === version) {
      return false;
    }

    this.#redoStack.push(redo);
    this.#undoStack.pop();

    return true;
  }

  /**
   * Re-applies the last undone transaction.
   *
   * @returns `false` if there is nothing to redo or the `change` event was canceled.
   */
  redo(): boolean {
    this.#flush();

    const entry = this.#redoStack.at(-1);

    if (!entry) {
      return false;
    }

    const { version } = this.#worksheet;
    const undo = entry.redo();

    if (this.#worksheet.version === version) {
      return false;
    }

    this.#undoStack.push(undo);
    this.#redoStack.pop();

    return true;
  }
}

export { WorksheetHistory };
