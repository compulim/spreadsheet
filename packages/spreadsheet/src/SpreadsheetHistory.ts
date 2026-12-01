import type { SpreadsheetRedo, SpreadsheetUndo } from './Spreadsheet.ts';

/**
 * Undo/redo history of a `Spreadsheet`. It remembers the `undo()` objects of committed `edit()` transactions and the
 * `redo()` objects returned by undoing them. The spreadsheet pushes to it only after a `change` event was not canceled.
 */
class SpreadsheetHistory {
  #undoStack: SpreadsheetUndo[] = [];

  #redoStack: SpreadsheetRedo[] = [];

  /** Whether `undo()` has anything to revert. */
  get canUndo(): boolean {
    return this.#undoStack.length > 0;
  }

  /** Whether `redo()` has anything to re-apply. */
  get canRedo(): boolean {
    return this.#redoStack.length > 0;
  }

  /** Last undo of the undo stack. */
  get lastUndo(): SpreadsheetUndo | undefined {
    return this.#undoStack.at(-1);
  }

  /** Clears the undo and redo stacks. */
  clear(): void {
    this.#undoStack = [];
    this.#redoStack = [];
  }

  /**
   * Adds the undo of a new transaction, clearing the redo stack. If `replaceLast`, it replaces the last undo instead.
   */
  push(undo: SpreadsheetUndo, replaceLast: boolean): void {
    replaceLast ? this.#undoStack.splice(-1, 1, undo) : this.#undoStack.push(undo);
    this.#redoStack = [];
  }

  /**
   * Reverts the last transaction.
   *
   * @returns `false` if there is nothing to undo or it was not undone (e.g. the `change` event was canceled).
   */
  undo(): boolean {
    const redo = this.#undoStack.at(-1)?.undo();

    if (!redo) {
      return false;
    }

    this.#undoStack.pop();
    this.#redoStack.push(redo);

    return true;
  }

  /**
   * Re-applies the last undone transaction.
   *
   * @returns `false` if there is nothing to redo or it was not redone (e.g. the `change` event was canceled).
   */
  redo(): boolean {
    const undo = this.#redoStack.at(-1)?.redo();

    if (!undo) {
      return false;
    }

    this.#redoStack.pop();
    this.#undoStack.push(undo);

    return true;
  }
}

export { SpreadsheetHistory };
