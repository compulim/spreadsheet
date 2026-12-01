/**
 * Undo/redo history of a `Spreadsheet`: two stacks of committed transactions. The spreadsheet replays the entries and
 * moves them between the stacks only after the `beforeinput` event was not canceled.
 */
class SpreadsheetHistory<T> {
  #undoStack: T[] = [];

  #redoStack: T[] = [];

  /** Whether there is an entry to undo. */
  get canUndo(): boolean {
    return this.#undoStack.length > 0;
  }

  /** Whether there is an entry to redo. */
  get canRedo(): boolean {
    return this.#redoStack.length > 0;
  }

  /** Entry to undo next. */
  get nextUndo(): T | undefined {
    return this.#undoStack.at(-1);
  }

  /** Entry to redo next. */
  get nextRedo(): T | undefined {
    return this.#redoStack.at(-1);
  }

  /** Clears the undo and redo stacks. */
  clear(): void {
    this.#undoStack = [];
    this.#redoStack = [];
  }

  /** Adds a new entry to undo, clearing the redo stack. */
  push(entry: T): void {
    this.#undoStack.push(entry);
    this.#redoStack = [];
  }

  /** Moves the entry to undo next to the redo stack, after it was undone. */
  undo(): void {
    const entry = this.#undoStack.pop();

    entry && this.#redoStack.push(entry);
  }

  /** Moves the entry to redo next to the undo stack, after it was redone. */
  redo(): void {
    const entry = this.#redoStack.pop();

    entry && this.#undoStack.push(entry);
  }
}

export { SpreadsheetHistory };
