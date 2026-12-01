import { formatValue, inferValue, parseCSV, parseDelimited, stringifyCSV } from './csv.ts';
import { getColumnName } from './getColumnName.ts';
import { SpreadsheetChangeEvent } from './SpreadsheetChangeEvent.ts';
import { SpreadsheetHistory } from './SpreadsheetHistory.ts';
import { type CellPosition, type CellRange, SpreadsheetSelection } from './SpreadsheetSelection.ts';
import {
  array,
  boolean,
  check,
  finite,
  type InferOutput,
  integer,
  is,
  literal,
  looseObject,
  minValue,
  nullish,
  object,
  optional,
  number,
  picklist,
  pipe,
  safeParse,
  string,
  union,
  unknown
} from 'valibot';
import { type Highlight, highlightSchema, parseHighlight, stringifyHighlight } from './highlight.ts';
import { CHANGE_EVENT_LOOP_LIMIT, COLUMN_COUNT, COLUMN_WIDTH, ROW_COUNT } from './constants.ts';
import changeCommitted from './private/changeCommitted.ts';
import reportError from './private/reportError.ts';
import mathRandomString from './private/mathRandomString.ts';

const isReadonlyArray: (value: unknown) => value is readonly unknown[] = Array.isArray;

type CellValue = boolean | number | string;
type CellBorder = { top: boolean; right: boolean; bottom: boolean; left: boolean };
type BorderEdges = 'left' | 'right' | 'top' | 'bottom' | 'outside' | 'inside';
type CellValueChange = { type: 'value'; x: number; y: number; value: CellValue; previousValue: CellValue };
type CellFormattingChange = {
  type: 'formatting';
  x: number;
  y: number;
  formatting: CellFormatting;
  previousFormatting: CellFormatting;
};
type CellMergeSize = { width: number; height: number };
type CellMergeChange = {
  type: 'merge';
  x: number;
  y: number;
  merge: CellMergeSize | undefined;
  previousMerge: CellMergeSize | undefined;
};
type CellMerge = { x: number; y: number; width: number; height: number };
type CellBorderChange = {
  type: 'border';
  x: number;
  y: number;
  edge: 'left' | 'top';
  border: boolean;
  previousBorder: boolean;
};
type CellAllowedValuesChange = {
  type: 'allowedValues';
  x: number;
  y: number;
  allowedValues: CellValue[] | undefined;
  previousAllowedValues: CellValue[] | undefined;
};
type CellChange = CellValueChange | CellFormattingChange | CellMergeChange | CellBorderChange | CellAllowedValuesChange;
type SpreadsheetChange = CellChange;
type CellInput = CellValue | null | undefined;
/** Reverts a transaction. Returns `undefined` if it was not reverted, e.g. the `change` event was canceled. */
type SpreadsheetUndo = { undo(): SpreadsheetRedo | undefined };
/** Re-applies a transaction. Returns `undefined` if it was not re-applied, e.g. the `change` event was canceled. */
type SpreadsheetRedo = { redo(): SpreadsheetUndo | undefined };
type SpreadsheetEditInit = { mergePreviousUndo?: boolean | undefined };
type CellUpdater = (value: CellValue | undefined, x: number, y: number) => CellInput;
type CellAlign = 'left' | 'center' | 'right';
type CellNumberFormat = 'currency' | 'date' | 'datetime' | 'duration' | 'percent';
/**
 * Editing functions, only usable inside the `edit()` callback.
 */
type SpreadsheetEdit = {
  /**
   * Sets values from a 2D array, starting at the given cell. Empty values clear the cell.
   *
   * @param x Column of the top-left cell.
   * @param y Row of the top-left cell.
   * @param values Values as `values[y][x]`, all rows must have the same length.
   */
  setValues(x: number, y: number, values: readonly (readonly CellInput[])[]): void;
  /**
   * Sets every cell of a range with an updater function.
   *
   * @param x Column of the top-left cell.
   * @param y Row of the top-left cell.
   * @param width Number of columns.
   * @param height Number of rows.
   * @param updater Function `(value, x, y) => nextValue`.
   */
  setValues(x: number, y: number, width: number, height: number, updater: CellUpdater): void;
  /**
   * Sets formattings from a 2D array, starting at the given cell.
   *
   * @param x Column of the top-left cell.
   * @param y Row of the top-left cell.
   * @param formattings Formattings as `formattings[y][x]`, all rows must have the same length. `null` removes
   *   formatting.
   */
  setFormattings(x: number, y: number, formattings: readonly (readonly FormattingInput[])[]): void;
  /**
   * Sets every cell of a range with an updater function.
   *
   * @param x Column of the top-left cell.
   * @param y Row of the top-left cell.
   * @param width Number of columns.
   * @param height Number of rows.
   * @param updater Function `(formatting, x, y) => nextFormatting`.
   */
  setFormattings(x: number, y: number, width: number, height: number, updater: FormattingUpdater): void;
  /**
   * Sets or unsets borders of a range.
   *
   * @param x Column of the top-left cell.
   * @param y Row of the top-left cell.
   * @param width Number of columns, or `Infinity` to the last column.
   * @param height Number of rows, or `Infinity` to the last row.
   * @param edges Edges to set, e.g. `new Set(['top', 'left'])`.
   * @param value `false` to unset the borders, defaults to `true`.
   */
  setBorder(
    x: number,
    y: number,
    width: number,
    height: number,
    edges: ReadonlySet<BorderEdges>,
    value?: boolean
  ): void;
  /**
   * Sets or unsets borders of entire rows.
   *
   * @param x `undefined` for entire rows.
   * @param y First row.
   * @param width Must be `Infinity`.
   * @param height Number of rows, or `Infinity` to the last row.
   * @param edges Edges to set, e.g. `new Set(['top', 'left'])`.
   * @param value `false` to unset the borders, defaults to `true`.
   */
  setBorder(
    x: undefined,
    y: number,
    width: number,
    height: number,
    edges: ReadonlySet<BorderEdges>,
    value?: boolean
  ): void;
  /**
   * Sets or unsets borders of entire columns.
   *
   * @param x First column.
   * @param y `undefined` for entire columns.
   * @param width Number of columns, or `Infinity` to the last column.
   * @param height Must be `Infinity`.
   * @param edges Edges to set, e.g. `new Set(['top', 'left'])`.
   * @param value `false` to unset the borders, defaults to `true`.
   */
  setBorder(
    x: number,
    y: undefined,
    width: number,
    height: number,
    edges: ReadonlySet<BorderEdges>,
    value?: boolean
  ): void;
  /**
   * Sets or unsets borders of all cells.
   *
   * @param x `undefined` for all columns.
   * @param y `undefined` for all rows.
   * @param width Must be `Infinity`.
   * @param height Must be `Infinity`.
   * @param edges Edges to set, e.g. `new Set(['top', 'left'])`.
   * @param value `false` to unset the borders, defaults to `true`.
   */
  setBorder(
    x: undefined,
    y: undefined,
    width: number,
    height: number,
    edges: ReadonlySet<BorderEdges>,
    value?: boolean
  ): void;
  /**
   * Restricts a cell to the given values.
   *
   * @param x Column of the cell.
   * @param y Row of the cell.
   * @param allowedValues Values the user can select, in order. `null`, `undefined` or an empty array removes the
   *   restriction.
   */
  setAllowedValues(x: number, y: number, allowedValues: readonly CellValue[] | null | undefined): void;
  /**
   * Merges a range of cells into a single cell.
   *
   * @param x Column of the top-left cell.
   * @param y Row of the top-left cell.
   * @param width Number of columns.
   * @param height Number of rows, defaults to `1`.
   */
  mergeCells(x: number, y: number, width: number, height?: number): void;
  /**
   * Unmerges the merged cell containing the given cell.
   *
   * @param x Column of the cell.
   * @param y Row of the cell.
   */
  unmergeCells(x: number, y: number): void;
  /**
   * Loads values from CSV, starting at A1.
   *
   * Alternatively, loads from multiple CSV files, as returned by `toCSV({ multiple: true })`. The `values` file is
   * required and other files are optional.
   *
   * @param textOrFiles CSV text of values, or multiple CSV files.
   */
  loadCSV(textOrFiles: string | SpreadsheetCSVFilesInput): void;
  /**
   * Replaces the content with an object returned by `toJSON()`.
   *
   * @param json Object returned by `toJSON()`.
   */
  loadJSON(json: unknown): void;
};

/**
 * Multiple CSV files of a spreadsheet, as returned by `toCSV({ multiple: true })`. Every file starts at A1 and has the
 * same number of columns, which covers every cell with a value, formatting, border, merged cell or allowed values, and
 * every column with a non-default width. Every file is empty (`''`) if there is nothing to save.
 *
 * - `values`: cell values.
 * - `formattings`: formatting of each cell as JSON, with only properties which are set, e.g.
 *   `{"bold":true,"italic":true}`.
 * - `borders`: top and left borders of each cell, separated by a space, e.g. `top left`, `top` or `left`. The right and
 *   bottom borders are not saved, as they are the left border of the cell on the right, and the top border of the cell
 *   below.
 * - `merges`: merged cells, the top-left cell is the size of the merged cell as `<width>x<height>`, e.g. `2x2` for
 *   A1:B2, and other cells of the merged cell are a single hyphen `-`. Merged cells must not overlap.
 * - `allowedValues`: allowed values of each cell as a JSON array, e.g. `["abc",123,true]`, or `["","abc"]` if the
 *   cell can be empty.
 * - `columnWidths`: a single row with the width of each column in pixels, e.g. `100,120.5,100`. It covers every column
 *   with a non-default width, and has the same number of columns as other files.
 */
type SpreadsheetCSVFiles = {
  values: string;
  formattings: string;
  borders: string;
  merges: string;
  allowedValues: string;
  columnWidths: string;
};
/** Multiple CSV files to load, `values` is required and other files are optional. */
type SpreadsheetCSVFilesInput = Readonly<Pick<SpreadsheetCSVFiles, 'values'>> &
  Partial<Readonly<Omit<SpreadsheetCSVFiles, 'values'>>>;
type ToCSVInit = { multiple?: boolean | undefined };

const BORDER_SIDES = ['top', 'left'] as const;
const CSV_FILE_NAMES = ['values', 'formattings', 'borders', 'merges', 'allowedValues', 'columnWidths'] as const;

const NUMBER_FORMATS = ['currency', 'date', 'datetime', 'duration', 'percent'] as const;

const integerSchema = pipe(number(), integer());
const nonNegativeIntegerSchema = pipe(number(), integer(), minValue(0));
const nonNegativeFiniteSchema = pipe(number(), finite(), minValue(0));
const positiveIntegerSchema = pipe(number(), integer(), minValue(1));
const gridSchema = pipe(
  array(array(unknown())),
  check(rows => rows.every(row => row.length === rows[0]!.length))
);
const cellValueSchema = union([boolean(), pipe(number(), finite()), string()]);
const cellInputSchema = nullish(cellValueSchema);
const allowedValuesInputSchema = nullish(array(cellValueSchema));
const formattingInputSchema = nullish(
  looseObject({
    bold: optional(boolean()),
    italic: optional(boolean()),
    underline: optional(boolean()),
    strikethrough: optional(boolean()),
    align: optional(picklist(['left', 'center', 'right'])),
    highlight: optional(highlightSchema),
    format: optional(picklist(NUMBER_FORMATS))
  })
);

const spreadsheetJSONSchema = object({
  version: literal(1),
  columnCount: positiveIntegerSchema,
  rowCount: positiveIntegerSchema,
  columnWidths: array(nonNegativeFiniteSchema),
  cells: array(
    object({
      x: nonNegativeIntegerSchema,
      y: nonNegativeIntegerSchema,
      value: cellValueSchema,
      formatting: optional(formattingInputSchema)
    })
  ),
  borders: array(
    object({
      x: nonNegativeIntegerSchema,
      y: nonNegativeIntegerSchema,
      top: optional(boolean()),
      left: optional(boolean())
    })
  ),
  merges: array(
    object({
      x: nonNegativeIntegerSchema,
      y: nonNegativeIntegerSchema,
      width: positiveIntegerSchema,
      height: positiveIntegerSchema
    })
  ),
  allowedValues: optional(
    array(
      object({
        x: nonNegativeIntegerSchema,
        y: nonNegativeIntegerSchema,
        values: array(cellValueSchema)
      })
    )
  )
});

/**
 * Serialized spreadsheet, as returned by `toJSON()`. UI states (selection and undo history) are not included.
 */
type SpreadsheetJSON = InferOutput<typeof spreadsheetJSONSchema>;

function parseSpreadsheetJSON(json: unknown): SpreadsheetJSON {
  const result = safeParse(spreadsheetJSONSchema, json);

  if (!result.success) {
    const path = result.issues[0].path?.map(({ key }) => String(key)).join('.');

    throw new TypeError(`Invalid spreadsheet JSON${path ? ` at "${path}"` : ''}: ${result.issues[0].message}`);
  }

  return result.output;
}

/**
 * `align` is `undefined` when not set: text is aligned left, numbers right and booleans center.
 * `highlight` is the background and text colors in hex, either can be empty to keep the default (e.g.
 * `{ background: '#c6efce', color: '' }`), `undefined` when not set.
 * `format` is how numbers are displayed, `undefined` when not set (as-is).
 */
type CellFormatting = {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  align: CellAlign | undefined;
  highlight: Highlight | undefined;
  format: CellNumberFormat | undefined;
};
/** Formatting for internal storage, `highlight` is stored as `"#background/#color"`. */
type StoredFormatting = Omit<CellFormatting, 'highlight'> & { highlight: string | undefined };
type FormattingInput = Partial<CellFormatting> | null | undefined;
type FormattingUpdater = (formatting: CellFormatting, x: number, y: number) => FormattingInput;

const DEFAULT_FORMATTING: Readonly<StoredFormatting> = Object.freeze({
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  align: undefined,
  highlight: undefined,
  format: undefined
});

function toCellFormatting({ highlight, ...formatting }: StoredFormatting): CellFormatting {
  return { ...formatting, highlight: parseHighlight(highlight) };
}

function isSameSelection(
  { activeCell, range }: SpreadsheetSelection,
  { column, row }: CellPosition,
  { left, top, right, bottom }: CellRange
): boolean {
  return (
    activeCell.column === column &&
    activeCell.row === row &&
    range.left === left &&
    range.top === top &&
    range.right === right &&
    range.bottom === bottom
  );
}

/**
 * A single spreadsheet of 50 columns by 10,000 rows (by default). Values are stored sparsely.
 * All coordinates (`x` for column, `y` for row) are zero-based.
 *
 * All modifications are made in a transaction, through the `edit` object passed to `edit()`:
 *
 * ```js
 * spreadsheet.edit(edit => {
 *   edit.setValues(0, 0, [['a', 'b']]);
 *   edit.setFormattings(0, 0, [[{ bold: true }]]);
 * });
 * ```
 *
 * When the transaction ends, a single `change` event (`SpreadsheetChangeEvent`) is dispatched with all changes, in order,
 * before they are applied: listeners still see the spreadsheet as it was. Each change has a `type` (`'value'`,
 * `'formatting'`, `'border'`, `'merge'` or `'allowedValues'`) and carries both the new and previous values, so listeners
 * know exactly what will be modified. If the callback throws, all of its changes are rolled back and no event is
 * dispatched. If a listener calls `preventDefault()` on the event, the changes are not applied, the version is kept and
 * nothing goes to the undo history, as if nothing had happened. Otherwise, the changes are applied after all listeners
 * are called. The same applies to the `change` event of an undo or redo.
 *
 * `edit()` called in a `change` event listener is queued, and runs after the changes of the event are applied (or not,
 * if canceled), with its own `change` event and undo history entry. It throws if `change` event listeners keep calling
 * `edit()` more than 100 times in a row, which is likely an infinite loop.
 *
 * Every transaction with changes gives the spreadsheet a new `version` (a GUID). Undoing a transaction restores the
 * version before it, and redoing restores the version after it.
 *
 * The spreadsheet also keeps an undo history of its transactions (`undo()`, `redo()`, `canUndo` and `canRedo`) and the
 * `selection`. The selection is not data: it is set directly, outside of `edit()`, and does not change the version.
 *
 * Events: `change` (`SpreadsheetChangeEvent`), `columnwidthchange` (`CustomEvent`), `selectionchange` and
 * `historychange` (undo/redo availability may have changed, dispatched asynchronously).
 */
class Spreadsheet extends EventTarget {
  #rows: (CellValue[] | undefined)[] = [];

  /**
   * Left and top borders of cells, keyed by `y * columnCount + x`. The right and bottom borders of a cell are the left
   * border of the cell on the right and the top border of the cell below.
   */
  #borders: Map<number, { top: boolean; left: boolean }> = new Map();

  /**
   * Formatting of cells, keyed by `y * columnCount + x`. Unformatted cells are not stored.
   */
  #formattings: Map<number, StoredFormatting> = new Map();

  /**
   * Merged cells, keyed by `y * columnCount + x` of the top-left cell, with the number of merged columns and rows.
   * Merged cells never overlap.
   */
  #merges: Map<number, CellMergeSize> = new Map();

  /**
   * Values the user can select for a cell, keyed by `y * columnCount + x`. Cells without allowed values are not stored.
   */
  #allowedValues: Map<number, readonly CellValue[]> = new Map();

  #columnWidths: number[];

  /** Changes of the current transaction, `undefined` outside of `edit()`. */
  #transaction: { changes: SpreadsheetChange[]; load: boolean } | undefined;

  /** Changes on every transaction with changes, restored by undo and redo. */
  #version: string = mathRandomString();

  /** Changes and versions of undo objects in the undo history, to merge them. */
  #undoTransactions: WeakMap<SpreadsheetUndo, { changes: CellChange[]; previousVersion: string; version: string }> =
    new WeakMap();

  #history: SpreadsheetHistory = new SpreadsheetHistory();

  /**
   * Whether a transaction, undo or redo is being committed: from its `change` event until the undo history and selection
   * are updated. Meanwhile, `edit()` is queued, and `undo()` and `redo()` do nothing.
   */
  #committing = false;

  /** Loop of the last `change` event, incremented by every `edit()` called in a `change` event listener. */
  #loop = 0;

  /** `edit()` called in `change` event listeners, to run after the event. */
  #queue: { callback: (edit: SpreadsheetEdit) => void; init: SpreadsheetEditInit | undefined; loop: number }[] = [];

  #historyChangeScheduled = false;

  #selection: SpreadsheetSelection = new SpreadsheetSelection({ column: 0, row: 0 });

  /** Range of the last selection set, before it was expanded to cover merged cells. */
  #requestedRange: CellRange = { left: 0, top: 0, right: 0, bottom: 0 };

  readonly columnCount: number;
  readonly rowCount: number;

  constructor({
    columnCount = COLUMN_COUNT,
    rowCount = ROW_COUNT,
    columnWidth = COLUMN_WIDTH
  }: { columnCount?: number; rowCount?: number; columnWidth?: number } = {}) {
    super();

    this.columnCount = columnCount;
    this.rowCount = rowCount;

    this.#columnWidths = new Array(columnCount).fill(columnWidth);
  }

  /**
   * Dispatches the `change` event, before its changes are applied.
   *
   * @returns `false` if the event was canceled, the caller must not apply the changes.
   */
  #dispatchChange(event: SpreadsheetChangeEvent, loop: number): boolean {
    this.#loop = loop;

    return this.dispatchEvent(event);
  }

  /** Runs a transaction, undo or redo, with `edit()` queued and `undo()`/`redo()` disabled meanwhile. */
  #commit<T>(fn: () => T): T {
    this.#committing = true;

    try {
      return fn();
    } finally {
      this.#committing = false;
    }
  }

  /**
   * After the changes of a `change` event are applied, notifies the app, updates the selection and schedules
   * `historychange`.
   */
  #committed(event: SpreadsheetChangeEvent, isEdit: boolean): void {
    changeCommitted.get(this)?.forEach(callback => callback(event, isEdit));

    // Merged cells may have been added or removed, the selection must cover whole merged cells.
    event.changes.some(({ type }) => type === 'merge') &&
      this.#applySelection(this.#selection.activeCell, this.#requestedRange);

    this.#scheduleHistoryChange();
  }

  #scheduleHistoryChange() {
    if (!this.#historyChangeScheduled) {
      this.#historyChangeScheduled = true;

      queueMicrotask(() => {
        this.#historyChangeScheduled = false;
        this.dispatchEvent(new Event('historychange'));
      });
    }
  }

  /**
   * Current selection. Returns the same instance until the selection changes.
   */
  get selection(): SpreadsheetSelection {
    return this.#selection;
  }

  /**
   * Selects cells. The selection is clamped to the spreadsheet, the active cell is moved to the top-left cell of its
   * merged cell and the range is expanded to cover merged cells partially in it. The getter returns the very same
   * instance, unless the selection was adjusted.
   *
   * Dispatches `selectionchange` if the selection changed.
   */
  set selection(selection: SpreadsheetSelection) {
    const { left, top, right, bottom } = selection.range;
    const topLeft = this.#clamp({ column: left, row: top });
    const bottomRight = this.#clamp({ column: right, row: bottom });

    this.#requestedRange = {
      left: topLeft.column,
      top: topLeft.row,
      right: bottomRight.column,
      bottom: bottomRight.row
    };
    this.#applySelection(this.#clamp(selection.activeCell), this.#requestedRange, selection);
  }

  #applySelection(activeCell: CellPosition, requestedRange: CellRange, candidate?: SpreadsheetSelection) {
    const mergeStart = this.getMerges(activeCell.column, activeCell.row, 1, 1)[0];
    const nextActiveCell = mergeStart ? { column: mergeStart.x, row: mergeStart.y } : activeCell;
    const range = this.#expandRange({
      left: Math.min(requestedRange.left, nextActiveCell.column),
      top: Math.min(requestedRange.top, nextActiveCell.row),
      right: Math.max(requestedRange.right, nextActiveCell.column),
      bottom: Math.max(requestedRange.bottom, nextActiveCell.row)
    });

    if (candidate && isSameSelection(candidate, nextActiveCell, range)) {
      const changed = !isSameSelection(this.#selection, nextActiveCell, range);

      this.#selection = candidate;
      changed && this.dispatchEvent(new Event('selectionchange'));
    } else if (!isSameSelection(this.#selection, nextActiveCell, range)) {
      this.#selection = new SpreadsheetSelection(nextActiveCell, range);
      this.dispatchEvent(new Event('selectionchange'));
    }
  }

  #clamp({ column, row }: CellPosition): CellPosition {
    return {
      column: Math.max(0, Math.min(this.columnCount - 1, column)),
      row: Math.max(0, Math.min(this.rowCount - 1, row))
    };
  }

  /**
   * Returns the range expanded to cover all merged cells partially in it.
   */
  #expandRange({ left, top, right, bottom }: CellRange): CellRange {
    // Expanding may cover more merged cells, so it repeats until nothing changes.
    for (let changed = true; changed;) {
      changed = false;

      for (const { x, y, width, height } of this.getMerges(left, top, right - left + 1, bottom - top + 1)) {
        if (x < left || y < top || x + width - 1 > right || y + height - 1 > bottom) {
          left = Math.min(left, x);
          top = Math.min(top, y);
          right = Math.max(right, x + width - 1);
          bottom = Math.max(bottom, y + height - 1);
          changed = true;
        }
      }
    }

    return { left, top, right, bottom };
  }

  /** Whether there are changes to undo. */
  get canUndo(): boolean {
    return this.#history.canUndo;
  }

  /** Whether there are undone changes to redo. */
  get canRedo(): boolean {
    return this.#history.canRedo;
  }

  /**
   * Reverts the last transaction and selects the changed cells. Never throws.
   *
   * Returns `false` if there is nothing to undo, the `change` event was canceled (`preventDefault()`), or it is called
   * inside the `edit()` callback or while a transaction is being committed (e.g. in a `change` event listener).
   */
  undo(): boolean {
    return this.#undoOrRedo('undo');
  }

  /**
   * Re-applies the last undone transaction and selects the changed cells. Never throws.
   *
   * Returns `false` if there is nothing to redo, the `change` event was canceled (`preventDefault()`), or it is called
   * inside the `edit()` callback or while a transaction is being committed (e.g. in a `change` event listener).
   */
  redo(): boolean {
    return this.#undoOrRedo('redo');
  }

  #undoOrRedo(action: 'undo' | 'redo'): boolean {
    if (this.#transaction || this.#committing) {
      return false;
    }

    const result = this.#commit(() => this.#history[action]());

    this.#drainQueue();

    return result;
  }

  /** Selects the cells changed by an undo or redo. */
  #selectChangedCells(changes: readonly CellChange[]): void {
    const cells: CellPosition[] = [];

    for (const change of changes) {
      if (change.type === 'merge') {
        // All cells of a merged cell are involved, not only the cells with content.
        const { width, height } = (change.merge || change.previousMerge)!;

        cells.push({ column: change.x, row: change.y }, { column: change.x + width - 1, row: change.y + height - 1 });
      } else if (change.type !== 'border') {
        cells.push({ column: change.x, row: change.y });
      }
    }

    if (cells.length) {
      const columns = cells.map(({ column }) => column);
      const rows = cells.map(({ row }) => row);
      const left = Math.min(...columns);
      const top = Math.min(...rows);

      this.selection = new SpreadsheetSelection(
        { column: left, row: top },
        { left, top, right: Math.max(...columns), bottom: Math.max(...rows) }
      );
    }
  }

  /** Version of the spreadsheet, a GUID replaced on every transaction with changes. */
  get version(): string {
    return this.#version;
  }

  #assertCell(x: number, y: number): void {
    if (!is(integerSchema, x) || x < 0 || x >= this.columnCount) {
      throw new RangeError(`X must be an integer between 0 and ${this.columnCount - 1}.`);
    } else if (!is(integerSchema, y) || y < 0 || y >= this.rowCount) {
      throw new RangeError(`Y must be an integer between 0 and ${this.rowCount - 1}.`);
    }
  }

  #assertWidth(width: number): void {
    if (!is(positiveIntegerSchema, width)) {
      throw new RangeError('Width must be a positive integer.');
    }
  }

  #assertHeight(height: number): void {
    if (!is(positiveIntegerSchema, height)) {
      throw new RangeError('Height must be a positive integer.');
    }
  }

  #assertSize(width: number, height: number): void {
    this.#assertWidth(width);
    this.#assertHeight(height);
  }

  /**
   * Returns the width of a column in pixels.
   */
  getColumnWidth(x: number): number {
    this.#assertCell(x, 0);

    return this.#columnWidths[x]!;
  }

  /**
   * Sets the width of a column in pixels. Not part of `edit()`: it is not undoable and does not change the `version`.
   * Dispatches a `columnwidthchange` event (`CustomEvent` with `detail` of `{ x, width, previousWidth }`) if changed.
   */
  setColumnWidth(x: number, width: number): void {
    this.#assertCell(x, 0);

    if (!is(nonNegativeFiniteSchema, width)) {
      throw new RangeError('Width must be a non-negative finite number.');
    } else if (this.#columnWidths[x] === width) {
      return;
    }

    const previousWidth = this.#columnWidths[x];

    this.#columnWidths[x] = width;
    this.dispatchEvent(new CustomEvent('columnwidthchange', { detail: { x, width, previousWidth } }));
  }

  /**
   * Returns the value of a cell, empty cells return `undefined`.
   */
  getValue(x: number, y: number): CellValue | undefined {
    this.#assertCell(x, y);

    return this.#rows[y]?.[x];
  }

  /**
   * Sets the value of a cell. Strings are trimmed. Setting an empty or whitespace-only string, `null` or `undefined` clears the cell.
   *
   * @param valueOrUpdater A value, or a function `(value, x, y) => nextValue`.
   */
  #setValue(x: number, y: number, valueOrUpdater: CellInput | CellUpdater): void {
    this.#assertCell(x, y);

    let value = typeof valueOrUpdater === 'function' ? valueOrUpdater(this.#rows[y]?.[x], x, y) : valueOrUpdater;

    if (!is(cellInputSchema, value)) {
      throw new TypeError(
        typeof value === 'number' ? 'Number value must be finite.' : 'Value must be a boolean, number or string.'
      );
    }

    if (value === null || value === undefined) {
      value = '';
    } else if (typeof value === 'string') {
      value = value.trim();
    }

    const cells = this.#rows[y];
    const previousValue = cells?.[x] ?? '';

    if (Object.is(previousValue, value)) {
      return;
    }

    if (value === '') {
      // Empty cells never keep formatting. Removed (and recorded) before the value, so undo restores the value first.
      this.#setFormatting(x, y, null);

      if (cells) {
        delete cells[x];

        if (!cells.some(() => true)) {
          delete this.#rows[y];
        }
      }
    } else {
      (cells || (this.#rows[y] = []))[x] = value;
    }

    this.#record({ type: 'value', x, y, value, previousValue });
  }

  /**
   * Returns the size of the used area, from A1 to the last row and the last column with a value (the bottom-right
   * cell of the used area may be empty). Returns `{ width: 0, height: 0 }` if the spreadsheet has no values.
   */
  getUsedSize(): { width: number; height: number } {
    let height = 0;
    let width = 0;

    this.#rows.forEach((cells, y) => {
      height = y + 1;
      cells!.forEach((_, x) => {
        width = Math.max(width, x + 1);
      });
    });

    return { width, height };
  }

  /**
   * Returns values of a range as a 2D array (`values[y][x]`). Empty cells are returned as `''`.
   */
  getValues(x: number, y: number, width: number, height: number): CellValue[][] {
    this.#assertSize(width, height);
    this.#assertCell(x, y);
    this.#assertCell(x + width - 1, y + height - 1);

    const values: CellValue[][] = [];

    for (let rowOffset = 0; rowOffset < height; rowOffset++) {
      const cells = this.#rows[y + rowOffset];
      const rowValues = new Array(width);

      for (let columnOffset = 0; columnOffset < width; columnOffset++) {
        rowValues[columnOffset] = cells?.[x + columnOffset] ?? '';
      }

      values.push(rowValues);
    }

    return values;
  }

  /**
   * Sets values from a 2D array (`values[y][x]`), starting at the given cell. The array must have at least one row and
   * one column, and all rows must have the same length. Values outside of the spreadsheet are ignored.
   *
   * Alternatively, sets every cell of a range with an updater function `(value, x, y) => nextValue`, e.g.
   * `setValues(x, y, width, height, () => '')` clears the range.
   */
  #setValues(x: number, y: number, values: readonly (readonly CellInput[])[]): void;
  #setValues(x: number, y: number, width: number, height: number, updater: CellUpdater): void;
  #setValues(
    x: number,
    y: number,
    width: readonly (readonly CellInput[])[] | number,
    height?: number,
    updater?: CellUpdater
  ): void {
    this.#assertCell(x, y);

    if (isReadonlyArray(width)) {
      const values = width;

      this.#assertGrid(values, 'Values');
      this.#forEachCell(x, y, values[0]!.length, values.length, (cellX, cellY) =>
        this.#setValue(cellX, cellY, values[cellY - y]![cellX - x])
      );
    } else {
      this.#assertSize(width, height!);

      if (typeof updater !== 'function') {
        throw new TypeError('Updater must be a function.');
      }

      this.#forEachCell(x, y, width, height!, (cellX, cellY) => this.#setValue(cellX, cellY, updater));
    }
  }

  /**
   * Asserts the argument is a 2D array with at least one row and one column, and all rows of the same length.
   */
  #assertGrid(grid: unknown, name: string): asserts grid is readonly (readonly unknown[])[] {
    if (!is(gridSchema, grid)) {
      throw new TypeError(`${name} must be a 2D array with all rows of the same length.`);
    }

    this.#assertSize(grid[0]?.length ?? 0, grid.length);
  }

  /**
   * Calls `fn` for every cell of a range, ignoring cells outside of the spreadsheet.
   */
  #forEachCell(x: number, y: number, width: number, height: number, fn: (x: number, y: number) => void): void {
    const right = Math.min(x + width, this.columnCount);
    const bottom = Math.min(y + height, this.rowCount);

    for (let cellY = y; cellY < bottom; cellY++) {
      for (let cellX = x; cellX < right; cellX++) {
        fn(cellX, cellY);
      }
    }
  }

  /**
   * Returns the borders of a cell.
   */
  getBorder(x: number, y: number): CellBorder {
    this.#assertCell(x, y);

    const own = this.#borders.get(y * this.columnCount + x);

    return {
      top: !!own?.top,
      right: x + 1 < this.columnCount && !!this.#borders.get(y * this.columnCount + x + 1)?.left,
      bottom: y + 1 < this.rowCount && !!this.#borders.get((y + 1) * this.columnCount + x)?.top,
      left: !!own?.left
    };
  }

  #setStoredEdge(x: number, y: number, side: 'left' | 'top', value: boolean): void {
    const key = y * this.columnCount + x;
    const previous = this.#borders.get(key) || { top: false, left: false };

    if (previous[side] === value) {
      return;
    }

    const next = { ...previous, [side]: value };

    next.top || next.left ? this.#borders.set(key, next) : this.#borders.delete(key);

    this.#record({ type: 'border', x, y, edge: side, border: value, previousBorder: previous[side] });
  }

  /**
   * Sets or unsets borders of a range:
   *
   * - `'left'`: left of the leftmost cells.
   * - `'right'`: right of the rightmost cells.
   * - `'top'`: top of the topmost cells.
   * - `'bottom'`: bottom of the bottommost cells.
   * - `'outside'`: all four sides of the range.
   * - `'inside'`: between cells inside the range.
   *
   * Pass `Infinity` as `width` to span to the end of the rows, `Infinity` as `height` to span to the end of the
   * columns. `x` and `y` can be `undefined` (same as `0`) only when `width` and `height` are `Infinity` respectively.
   * For example, `setBorder(1, undefined, 2, Infinity, edges)` is columns B to C and
   * `setBorder(undefined, 4, Infinity, 1, edges)` is row 5.
   *
   * The right and bottom borders are stored as the left border of the cell on the right and the top border of the
   * cell below, and are ignored on the last column and row.
   * Records a `border` change (with `x` and `y` of the cell storing the edge) for each stored edge changed.
   *
   * `edges` is a `Set` of edges to apply together, for example `new Set(['top', 'left'])`. `'outside'` is a shortcut
   * of `'left'`, `'right'`, `'top'` and `'bottom'`.
   *
   * @param value `false` to unset the borders.
   */
  #setBorder(
    x: number | undefined,
    y: number | undefined,
    width: number,
    height: number,
    edges: ReadonlySet<BorderEdges>,
    value: boolean = true
  ): void {
    width === Infinity || this.#assertWidth(width);
    height === Infinity || this.#assertHeight(height);

    if (x === undefined && width !== Infinity) {
      throw new RangeError('Width must be Infinity when X is undefined.');
    } else if (y === undefined && height !== Infinity) {
      throw new RangeError('Height must be Infinity when Y is undefined.');
    }

    const left = x ?? 0;
    const top = y ?? 0;

    this.#assertCell(left, top);

    const right = width === Infinity ? this.columnCount - 1 : left + width - 1;
    const bottom = height === Infinity ? this.rowCount - 1 : top + height - 1;

    this.#assertCell(right, bottom);

    const set = new Set(edges);

    if (set.delete('outside')) {
      set.add('left').add('right').add('top').add('bottom');
    }

    for (let cellY = top; cellY <= bottom; cellY++) {
      for (let cellX = left; cellX <= right; cellX++) {
        if (set.has('inside')) {
          // Merged cells have no inner borders.
          cellX > left &&
            !(value && this.#isInsideMerge(cellX, cellY, 'left')) &&
            this.#setStoredEdge(cellX, cellY, 'left', value);
          cellY > top &&
            !(value && this.#isInsideMerge(cellX, cellY, 'top')) &&
            this.#setStoredEdge(cellX, cellY, 'top', value);
        }

        set.has('left') &&
          cellX === left &&
          !(value && this.#isInsideMerge(cellX, cellY, 'left')) &&
          this.#setStoredEdge(cellX, cellY, 'left', value);
        set.has('top') &&
          cellY === top &&
          !(value && this.#isInsideMerge(cellX, cellY, 'top')) &&
          this.#setStoredEdge(cellX, cellY, 'top', value);
        set.has('right') &&
          cellX === right &&
          cellX + 1 < this.columnCount &&
          !(value && this.#isInsideMerge(cellX + 1, cellY, 'left')) &&
          this.#setStoredEdge(cellX + 1, cellY, 'left', value);
        set.has('bottom') &&
          cellY === bottom &&
          cellY + 1 < this.rowCount &&
          !(value && this.#isInsideMerge(cellX, cellY + 1, 'top')) &&
          this.#setStoredEdge(cellX, cellY + 1, 'top', value);
      }
    }
  }

  /**
   * Sets the formatting of a cell. Missing properties are set to default. Setting `null`, `undefined` or the default
   * formatting removes the formatting. Empty cells cannot be formatted and are left as-is. Records a
   * `formatting` change if changed.
   *
   * @param formattingOrUpdater A formatting, or a function `(formatting, x, y) => nextFormatting`.
   */
  #setFormatting(x: number, y: number, formattingOrUpdater: FormattingInput | FormattingUpdater): void {
    if ((this.#rows[y]?.[x] ?? '') === '') {
      return;
    }

    const key = y * this.columnCount + x;
    const input =
      typeof formattingOrUpdater === 'function'
        ? formattingOrUpdater(toCellFormatting(this.#formattings.get(key) || DEFAULT_FORMATTING), x, y)
        : formattingOrUpdater;

    const result = safeParse(formattingInputSchema, input);

    if (!result.success) {
      const path = result.issues[0].path?.map(({ key }) => String(key)).join('.');

      throw new TypeError(`Invalid formatting${path ? ` at "${path}"` : ''}: ${result.issues[0].message}`);
    }

    const { output } = result;
    const formatting: StoredFormatting = {
      bold: !!output?.bold,
      italic: !!output?.italic,
      underline: !!output?.underline,
      strikethrough: !!output?.strikethrough,
      align: output?.align ?? undefined,
      highlight: output?.highlight ? stringifyHighlight(output.highlight) : undefined,
      format: output?.format ?? undefined
    };

    const previous = this.#formattings.get(key) || DEFAULT_FORMATTING;
    const isEqual = (a: StoredFormatting, b: StoredFormatting): boolean =>
      a.bold === b.bold &&
      a.italic === b.italic &&
      a.underline === b.underline &&
      a.strikethrough === b.strikethrough &&
      a.align === b.align &&
      a.highlight === b.highlight &&
      a.format === b.format;

    if (isEqual(previous, formatting)) {
      return;
    }

    isEqual(formatting, DEFAULT_FORMATTING) ? this.#formattings.delete(key) : this.#formattings.set(key, formatting);

    this.#record({
      type: 'formatting',
      x,
      y,
      formatting: toCellFormatting(formatting),
      previousFormatting: toCellFormatting(previous)
    });
  }

  /**
   * Returns formattings of a range as a 2D array (`formattings[y][x]`). Unformatted cells return the default
   * formatting (no styles, `align` of `undefined`).
   */
  getFormattings(x: number, y: number, width: number, height: number): CellFormatting[][] {
    this.#assertSize(width, height);
    this.#assertCell(x, y);
    this.#assertCell(x + width - 1, y + height - 1);

    const formattings: CellFormatting[][] = [];

    for (let rowOffset = 0; rowOffset < height; rowOffset++) {
      const row = [];

      for (let columnOffset = 0; columnOffset < width; columnOffset++) {
        row.push(
          toCellFormatting(
            this.#formattings.get((y + rowOffset) * this.columnCount + x + columnOffset) || DEFAULT_FORMATTING
          )
        );
      }

      formattings.push(row);
    }

    return formattings;
  }

  /**
   * Sets formattings from a 2D array (`formattings[y][x]`), starting at the given cell. The array must have at least
   * one row and one column, and all rows must have the same length. Formattings outside of the spreadsheet are ignored.
   *
   * Alternatively, sets every cell of a range with an updater function `(formatting, x, y) => nextFormatting`, e.g.
   * `setFormattings(x, y, width, height, () => null)` removes formatting of the range.
   */
  #setFormattings(x: number, y: number, formattings: readonly (readonly FormattingInput[])[]): void;
  #setFormattings(x: number, y: number, width: number, height: number, updater: FormattingUpdater): void;
  #setFormattings(
    x: number,
    y: number,
    width: readonly (readonly FormattingInput[])[] | number,
    height?: number,
    updater?: FormattingUpdater
  ): void {
    this.#assertCell(x, y);

    if (isReadonlyArray(width)) {
      const formattings = width;

      this.#assertGrid(formattings, 'Formattings');
      this.#forEachCell(x, y, formattings[0]!.length, formattings.length, (cellX, cellY) =>
        this.#setFormatting(cellX, cellY, formattings[cellY - y]![cellX - x])
      );
    } else {
      this.#assertSize(width, height!);

      if (typeof updater !== 'function') {
        throw new TypeError('Updater must be a function.');
      }

      this.#forEachCell(x, y, width, height!, (cellX, cellY) => this.#setFormatting(cellX, cellY, updater));
    }
  }

  /**
   * Returns the values the user can select for a cell, or `undefined` if the cell is free to edit.
   */
  getAllowedValues(x: number, y: number): CellValue[] | undefined {
    this.#assertCell(x, y);

    const allowedValues = this.#allowedValues.get(y * this.columnCount + x);

    return allowedValues && [...allowedValues];
  }

  /**
   * Sets the values the user can select for a cell, in order. Only the value of the cell is restricted, not its
   * formatting. Strings are trimmed and duplicates are ignored. An empty string `''` allows the cell to be empty. Setting
   * `null`, `undefined` or an empty array makes the cell free to edit again.
   *
   * Allowed values are kept when the cell is cleared. Records an `allowedValues` change if changed.
   *
   * Low-level setter used by undo, redo, rollback and `loadJSON()`, which keeps the value of the cell as-is.
   */
  #setAllowedValues(x: number, y: number, allowedValues: readonly CellValue[] | null | undefined): void {
    this.#assertCell(x, y);

    if (!is(allowedValuesInputSchema, allowedValues)) {
      throw new TypeError('Allowed values must be an array of booleans, finite numbers or strings.');
    }

    const values: CellValue[] = [];

    for (let value of allowedValues || []) {
      typeof value === 'string' && (value = value.trim());
      !values.some(existing => Object.is(existing, value)) && values.push(value);
    }

    const key = y * this.columnCount + x;
    const previous = this.#allowedValues.get(key);

    if (
      (previous?.length || 0) === values.length &&
      values.every((value, index) => Object.is(value, previous![index]))
    ) {
      return;
    }

    values.length ? this.#allowedValues.set(key, Object.freeze(values)) : this.#allowedValues.delete(key);

    this.#record({
      type: 'allowedValues',
      x,
      y,
      allowedValues: values.length ? [...values] : undefined,
      previousAllowedValues: previous && [...previous]
    });
  }

  /**
   * Sets the allowed values of a cell, same as `#setAllowedValues()`. If the value of the cell is not one of the allowed
   * values, it is set to the first allowed value. An empty cell is kept empty only if `''` is allowed.
   */
  #restrictToAllowedValues(x: number, y: number, allowedValues: readonly CellValue[] | null | undefined): void {
    this.#setAllowedValues(x, y, allowedValues);

    const values = this.#allowedValues.get(y * this.columnCount + x);
    const value = this.#rows[y]?.[x] ?? '';

    values && !values.some(allowed => Object.is(allowed, value)) && this.#setValue(x, y, values[0]!);
  }

  /**
   * Returns merged cells intersecting a range (the whole spreadsheet by default), in no particular order. Cost is
   * proportional to the number of merged cells, not to the size of the spreadsheet.
   */
  getMerges(
    x: number = 0,
    y: number = 0,
    width: number = this.columnCount - x,
    height: number = this.rowCount - y
  ): CellMerge[] {
    this.#assertSize(width, height);

    const merges: CellMerge[] = [];

    for (const [key, size] of this.#merges) {
      const left = key % this.columnCount;
      const top = Math.floor(key / this.columnCount);

      left < x + width &&
        left + size.width > x &&
        top < y + height &&
        top + size.height > y &&
        merges.push({ x: left, y: top, ...size });
    }

    return merges;
  }

  /**
   * Returns `true` if the edge of a cell is inside a merged cell.
   */
  #isInsideMerge(x: number, y: number, side: 'left' | 'top'): boolean {
    const merge = this.getMerges(x, y, 1, 1)[0];

    return !!merge && (side === 'left' ? merge.x !== x : merge.y !== y);
  }

  /**
   * @param size `undefined` to unmerge.
   */
  #setMerge(x: number, y: number, size: CellMergeSize | undefined): void {
    const key = y * this.columnCount + x;
    const previousMerge = this.#merges.get(key);

    if (previousMerge?.width === size?.width && previousMerge?.height === size?.height) {
      return;
    }

    if (size) {
      this.#assertCell(x + size.width - 1, y + size.height - 1);

      const overlap = this.getMerges(x, y, size.width, size.height).find(merge => merge.x !== x || merge.y !== y);

      if (overlap) {
        throw new Error(`Merged cells must not overlap, the merged cell at (${overlap.x}, ${overlap.y}) overlaps.`);
      }

      this.#merges.set(key, { ...size });
    } else {
      this.#merges.delete(key);
    }

    this.#record({
      type: 'merge',
      x,
      y,
      merge: size && { ...size },
      previousMerge: previousMerge && { ...previousMerge }
    });
  }

  /**
   * Merges a range of cells into a single cell. Merged cells overlapping the range are merged together.
   *
   * Non-empty values are concatenated (row by row, separated by a space) into the top-left cell and other cells are
   * cleared. The formatting of the first non-empty cell is used. Borders between the merged cells are removed.
   */
  #mergeCells(x: number, y: number, width: number, height: number = 1): void {
    this.#assertSize(width, height);
    this.#assertCell(x, y);
    this.#assertCell(x + width - 1, y + height - 1);

    let left = x;
    let top = y;
    let right = x + width - 1;
    let bottom = y + height - 1;

    // Expanding to cover a merged cell may partially cover more merged cells, so it repeats until nothing changes.
    for (let changed = true; changed;) {
      changed = false;

      for (const merge of this.getMerges(left, top, right - left + 1, bottom - top + 1)) {
        if (
          merge.x < left ||
          merge.y < top ||
          merge.x + merge.width - 1 > right ||
          merge.y + merge.height - 1 > bottom
        ) {
          left = Math.min(left, merge.x);
          top = Math.min(top, merge.y);
          right = Math.max(right, merge.x + merge.width - 1);
          bottom = Math.max(bottom, merge.y + merge.height - 1);
          changed = true;
        }
      }
    }

    if (left === right && top === bottom) {
      return;
    }

    const values: CellValue[] = [];
    let formatting: CellFormatting | undefined;

    for (const merge of this.getMerges(left, top, right - left + 1, bottom - top + 1)) {
      this.#setMerge(merge.x, merge.y, undefined);
    }

    for (let row = top; row <= bottom; row++) {
      for (let column = left; column <= right; column++) {
        const value = this.#rows[row]?.[column];

        if (value !== undefined && value !== '') {
          values.push(value);
          formatting ||= this.getFormattings(column, row, 1, 1)[0]![0];
        }
      }
    }

    this.#setValue(left, top, values.length > 1 ? values.map(formatValue).join(' ') : (values[0] ?? ''));
    formatting && this.#setFormatting(left, top, formatting);

    for (let row = top; row <= bottom; row++) {
      for (let column = left; column <= right; column++) {
        (column !== left || row !== top) && this.#setValue(column, row, '');
        column > left && this.#setStoredEdge(column, row, 'left', false);
        row > top && this.#setStoredEdge(column, row, 'top', false);
      }
    }

    this.#setMerge(left, top, { width: right - left + 1, height: bottom - top + 1 });
  }

  /**
   * Unmerges the merged cell containing a cell. The content stays in the top-left cell.
   */
  #unmergeCells(x: number, y: number): void {
    this.#assertCell(x, y);

    const merge = this.getMerges(x, y, 1, 1)[0];

    merge && this.#setMerge(merge.x, merge.y, undefined);
  }

  /**
   * Serializes the values of the spreadsheet into CSV.
   *
   * With `{ multiple: true }`, serializes into multiple CSV files: values, formattings, borders, merged cells, allowed
   * values and column widths (see `SpreadsheetCSVFiles`).
   */
  toCSV(init?: { multiple?: false | undefined }): string;
  toCSV(init: { multiple: true }): SpreadsheetCSVFiles;
  toCSV(init?: ToCSVInit): string | SpreadsheetCSVFiles;
  toCSV({ multiple }: ToCSVInit = {}): string | SpreadsheetCSVFiles {
    const { width, height } = this.getUsedSize();
    const values = width && height ? stringifyCSV(this.getValues(0, 0, width, height)) : '';

    if (!multiple) {
      return values;
    }

    // All files have the same number of columns, covering every cell with a value, formatting, border, merged cell or
    // allowed values, and every column with a non-default width.
    let csvWidth = width;
    let csvHeight = height;

    for (const map of [this.#formattings, this.#borders, this.#allowedValues] as Map<number, unknown>[]) {
      for (const key of map.keys()) {
        csvWidth = Math.max(csvWidth, (key % this.columnCount) + 1);
        csvHeight = Math.max(csvHeight, Math.floor(key / this.columnCount) + 1);
      }
    }

    // Text of every cell of merged cells: `<width>x<height>` for the top-left cell and `-` for other cells.
    const mergeTexts = new Map<number, string>();

    for (const { x, y, width, height } of this.getMerges()) {
      for (let row = y; row < y + height; row++) {
        for (let column = x; column < x + width; column++) {
          mergeTexts.set(row * this.columnCount + column, row === y && column === x ? `${width}x${height}` : '-');
        }
      }

      csvWidth = Math.max(csvWidth, x + width);
      csvHeight = Math.max(csvHeight, y + height);
    }

    this.#columnWidths.forEach(
      (columnWidth, x) => columnWidth !== COLUMN_WIDTH && (csvWidth = Math.max(csvWidth, x + 1))
    );

    // If only column widths are saved, other files have a single empty row, so they have the same number of columns.
    csvWidth && (csvHeight = Math.max(csvHeight, 1));

    const stringify = (getCell: (x: number, y: number) => CellValue): string => {
      const rows: CellValue[][] = [];

      for (let y = 0; y < csvHeight; y++) {
        const row: CellValue[] = [];

        for (let x = 0; x < csvWidth; x++) {
          row.push(getCell(x, y));
        }

        rows.push(row);
      }

      return stringifyCSV(rows);
    };

    return {
      values: stringify((x, y) => this.getValue(x, y) ?? ''),
      formattings: stringify((x, y) => {
        const formatting = toCellFormatting(this.#formattings.get(y * this.columnCount + x) || DEFAULT_FORMATTING);
        const entries = Object.entries(formatting).filter(([, value]) => value !== false && value !== undefined);

        return entries.length ? JSON.stringify(Object.fromEntries(entries)) : '';
      }),
      borders: stringify((x, y) => {
        const border = this.#borders.get(y * this.columnCount + x);

        return border ? BORDER_SIDES.filter(side => border[side]).join(' ') : '';
      }),
      merges: stringify((x, y) => mergeTexts.get(y * this.columnCount + x) ?? ''),
      allowedValues: stringify((x, y) => {
        const allowedValues = this.#allowedValues.get(y * this.columnCount + x);

        return allowedValues ? JSON.stringify(allowedValues) : '';
      }),
      columnWidths: csvWidth ? stringifyCSV([this.#columnWidths.slice(0, csvWidth)]) : ''
    };
  }

  /**
   * Creates a spreadsheet from CSV, or from multiple CSV files as returned by `toCSV({ multiple: true })`.
   */
  static fromCSV(textOrFiles: string | SpreadsheetCSVFilesInput): Spreadsheet {
    const spreadsheet = new Spreadsheet();

    spreadsheet.edit(edit => edit.loadCSV(textOrFiles));

    return spreadsheet;
  }

  /**
   * Loads values from CSV, or multiple CSV files, into this spreadsheet. The `change` event of the transaction has
   * `load` set to `true`, as loading is not meant to be undoable. Cells outside of this spreadsheet are ignored.
   *
   * Values are loaded first, so formattings of empty cells are ignored. Borders, merged cells and allowed values are only
   * added, and the values of cells are kept as-is, even if not one of the allowed values. Values of hidden cells (cells
   * of merged cells other than the top-left cell) are cleared. Merged cells must not overlap with each other, nor with
   * merged cells already in this spreadsheet, and must be inside of this spreadsheet. Column widths, if any, must be a
   * single row of non-negative numbers, are set after the content is loaded and are not rolled back.
   */
  #loadCSV(textOrFiles: string | SpreadsheetCSVFilesInput): void {
    const files: SpreadsheetCSVFilesInput = typeof textOrFiles === 'string' ? { values: textOrFiles } : textOrFiles;

    if (!files || typeof files !== 'object') {
      throw new TypeError('CSV must be a string or an object of CSV files.');
    }

    for (const name of CSV_FILE_NAMES) {
      if (
        name === 'values'
          ? typeof files[name] !== 'string'
          : files[name] !== undefined && typeof files[name] !== 'string'
      ) {
        throw new TypeError(`CSV file "${name}" must be a string.`);
      }
    }

    // Validates column widths before loading anything.
    const columnWidthRows = parseDelimited(files.columnWidths || '', ',');

    if (columnWidthRows.length > 1) {
      throw new TypeError('Invalid column widths: Column widths must be a single row.');
    }

    const columnWidths = (columnWidthRows[0] || []).map((text, x) => {
      text = text.trim();

      const width = inferValue(text);

      if (!is(nonNegativeFiniteSchema, width)) {
        throw new TypeError(
          `Invalid column width at ${getColumnName(x)}1: Column width must be a non-negative finite number, got "${text}".`
        );
      }

      return width;
    });

    // CSV rows may have different lengths, set them row by row.
    parseCSV(files.values)
      .slice(0, this.rowCount)
      .forEach((row, y) => row.length && this.#setValues(0, y, [row]));

    this.#forEachCSVCell(files.formattings, 'formatting', (x, y, text) =>
      this.#setFormatting(x, y, JSON.parse(text) as FormattingInput)
    );

    this.#forEachCSVCell(files.borders, 'border', (x, y, text) => {
      for (const side of text.split(/\s+/u)) {
        if (side === 'top' || side === 'left') {
          this.#setStoredEdge(x, y, side, true);
        } else {
          // Right and bottom borders are the left border of the cell on the right, and the top border of the cell below.
          throw new TypeError(`Border must be "top" or "left", got "${side}".`);
        }
      }
    });

    this.#loadCSVMerges(files.merges);

    this.#forEachCSVCell(files.allowedValues, 'allowed values', (x, y, text) =>
      this.#setAllowedValues(x, y, JSON.parse(text))
    );

    this.#clearHiddenCells();

    (this.#transaction as { load: boolean }).load = true;

    columnWidths.slice(0, this.columnCount).forEach((width, x) => this.setColumnWidth(x, width));
  }

  /**
   * Clears values (and formattings) of hidden cells, i.e. cells of merged cells other than the top-left cell.
   */
  #clearHiddenCells(): void {
    for (const { x, y, width, height } of this.getMerges()) {
      this.#setValues(x, y, width, height, (value, column, row) => (column === x && row === y ? value : ''));
    }
  }

  /**
   * Loads merged cells from CSV: the top-left cell is `<width>x<height>` and other cells of the merged cell are `-`.
   * Throws `TypeError` if a merged cell is invalid, overlaps with another merged cell, or if a `-` cell is not part of
   * exactly one merged cell. Cells outside of the spreadsheet are ignored.
   */
  #loadCSVMerges(text: string | undefined): void {
    const merges: CellMerge[] = [];
    /** Name of the top-left cell of the merged cell covering a cell, keyed by `y * columnCount + x`. */
    const owners = new Map<number, string>();
    const hyphens = new Set<number>();

    this.#forEachCSVCell(text, 'merged cell', (x, y, cellText) => {
      if (cellText === '-') {
        hyphens.add(y * this.columnCount + x);

        return;
      }

      const match = /^(\d+)x(\d+)$/u.exec(cellText);
      const width = match ? +match[1]! : 0;
      const height = match ? +match[2]! : 0;

      if (!(width >= 1 && height >= 1 && Number.isSafeInteger(width) && Number.isSafeInteger(height))) {
        throw new TypeError(
          `Merged cell must be "<width>x<height>" with positive integers (e.g. "2x2") or "-", got "${cellText}".`
        );
      } else if (x + width > this.columnCount || y + height > this.rowCount) {
        throw new TypeError(`Merged cell "${cellText}" must be inside of the spreadsheet.`);
      }

      for (let row = y; row < y + height; row++) {
        for (let column = x; column < x + width; column++) {
          const key = row * this.columnCount + column;
          const owner = owners.get(key);

          if (owner) {
            throw new TypeError(
              `Merged cells must not overlap, ${getColumnName(column)}${row + 1} is also part of the merged cell at ${owner}.`
            );
          }

          owners.set(key, `${getColumnName(x)}${y + 1}`);
        }
      }

      merges.push({ x, y, width, height });
    });

    // Every cell of a merged cell, except the top-left cell, must be "-", and every "-" must be part of a merged cell.

    for (const { x, y, width, height } of merges) {
      for (let row = y; row < y + height; row++) {
        for (let column = x; column < x + width; column++) {
          const key = row * this.columnCount + column;

          if ((column !== x || row !== y) && !hyphens.delete(key)) {
            throw new TypeError(
              `Invalid merged cell at ${getColumnName(column)}${row + 1}: Cell must be "-" as it is part of the merged cell at ${getColumnName(x)}${y + 1}.`
            );
          }
        }
      }
    }

    const [strayHyphen] = hyphens;

    if (strayHyphen !== undefined) {
      throw new TypeError(
        `Invalid merged cell at ${getColumnName(strayHyphen % this.columnCount)}${Math.floor(strayHyphen / this.columnCount) + 1}: "-" must be part of a merged cell.`
      );
    }

    for (const { x, y, width, height } of merges) {
      try {
        this.#setMerge(x, y, { width, height });
      } catch (error) {
        throw new TypeError(`Invalid merged cell at ${getColumnName(x)}${y + 1}: ${(error as Error).message}`, {
          cause: error
        });
      }
    }
  }

  /**
   * Calls `fn` with the trimmed text of every non-empty cell of the CSV, ignoring cells outside of the spreadsheet.
   * Errors thrown by `fn` are rethrown as `TypeError` with the name of the cell.
   */
  #forEachCSVCell(text: string | undefined, name: string, fn: (x: number, y: number, text: string) => void): void {
    parseDelimited(text || '', ',')
      .slice(0, this.rowCount)
      .forEach((row, y) =>
        row.slice(0, this.columnCount).forEach((cellText, x) => {
          cellText = cellText.trim();

          if (cellText) {
            try {
              fn(x, y, cellText);
            } catch (error) {
              throw new TypeError(`Invalid ${name} at ${getColumnName(x)}${y + 1}: ${(error as Error).message}`, {
                cause: error
              });
            }
          }
        })
      );
  }

  /**
   * Serializes the spreadsheet into a JSON-compatible object: values, formattings, borders, merged cells, allowed values
   * and column widths. UI states (selection and undo history) are not included.
   */
  toJSON(): SpreadsheetJSON {
    const cells: SpreadsheetJSON['cells'] = [];

    this.#rows.forEach((row, y) =>
      row!.forEach((value, x) => {
        const stored = this.#formattings.get(y * this.columnCount + x);

        cells.push(stored ? { x, y, value, formatting: toCellFormatting(stored) } : { x, y, value });
      })
    );

    // Sorted by key, so the output does not depend on the order of edits.
    const sortedKeys = <T>(map: Map<number, T>) => [...map.keys()].sort((a, b) => a - b);

    return {
      version: 1,
      columnCount: this.columnCount,
      rowCount: this.rowCount,
      columnWidths: [...this.#columnWidths],
      cells,
      borders: sortedKeys(this.#borders).map(key => {
        const { top, left } = this.#borders.get(key)!;

        return { x: key % this.columnCount, y: Math.floor(key / this.columnCount), top, left };
      }),
      merges: sortedKeys(this.#merges).map(key => ({
        x: key % this.columnCount,
        y: Math.floor(key / this.columnCount),
        ...this.#merges.get(key)!
      })),
      allowedValues: sortedKeys(this.#allowedValues).map(key => ({
        x: key % this.columnCount,
        y: Math.floor(key / this.columnCount),
        values: [...this.#allowedValues.get(key)!]
      }))
    };
  }

  /**
   * Creates a spreadsheet from an object returned by `toJSON()`.
   */
  static fromJSON(json: unknown): Spreadsheet {
    const { columnCount, rowCount } = parseSpreadsheetJSON(json);
    const spreadsheet = new Spreadsheet({ columnCount, rowCount });

    spreadsheet.edit(edit => edit.loadJSON(json));

    return spreadsheet;
  }

  /**
   * Replaces the content of this spreadsheet with an object returned by `toJSON()`. Cells outside of this spreadsheet
   * throw. The `change` event of the transaction has `load` set to `true`, as loading is not meant to be undoable.
   * Values of hidden cells (cells of merged cells other than the top-left cell) are cleared. Column widths are set after
   * the content is loaded and are not rolled back.
   */
  #loadJSON(json: unknown): void {
    const { allowedValues = [], cells, borders, merges, columnWidths } = parseSpreadsheetJSON(json);

    for (const { x, y } of this.getMerges()) {
      this.#setMerge(x, y, undefined);
    }

    for (const key of [...this.#allowedValues.keys()]) {
      this.#setAllowedValues(key % this.columnCount, Math.floor(key / this.columnCount), undefined);
    }

    for (const [key, { top, left }] of [...this.#borders]) {
      const x = key % this.columnCount;
      const y = Math.floor(key / this.columnCount);

      top && this.#setStoredEdge(x, y, 'top', false);
      left && this.#setStoredEdge(x, y, 'left', false);
    }

    const { width, height } = this.getUsedSize();

    width && height && this.#setValues(0, 0, width, height, () => '');

    for (const { x, y, value, formatting } of cells) {
      this.#setValue(x, y, value);
      formatting && this.#setFormatting(x, y, formatting as FormattingInput);
    }

    for (const { x, y, top, left } of borders) {
      this.#assertCell(x, y);
      top && this.#setStoredEdge(x, y, 'top', true);
      left && this.#setStoredEdge(x, y, 'left', true);
    }

    for (const { x, y, width, height } of merges) {
      this.#assertCell(x, y);
      this.#setMerge(x, y, { width, height });
    }

    for (const { x, y, values } of allowedValues) {
      this.#setAllowedValues(x, y, values);
    }

    this.#clearHiddenCells();

    (this.#transaction as { load: boolean }).load = true;

    columnWidths.slice(0, this.columnCount).forEach((width, x) => this.setColumnWidth(x, width));
  }

  #record(change: SpreadsheetChange): void {
    (this.#transaction as { changes: SpreadsheetChange[] }).changes.push(change);
  }

  /**
   * Modifies the spreadsheet in a transaction. The callback receives an `edit` object with all editing functions, which
   * is only usable until the callback returns. When the transaction ends, a single `change` event
   * (`SpreadsheetChangeEvent`) is dispatched with all changes, unless nothing changed.
   *
   * If the callback throws, all of its changes are rolled back, no event is dispatched, and the error is rethrown.
   * The `change` event is dispatched before the changes are applied. If a listener calls `preventDefault()`, they are
   * not applied (except column widths set by `loadJSON()`, which are applied immediately), the version is kept and
   * nothing goes to the undo history. Otherwise, they are applied after all listeners are called.
   * Calling `edit()` inside a transaction joins it, and `init` is ignored.
   *
   * Calling `edit()` in a `change` event listener (or any listener while a transaction is being committed, e.g.
   * `selectionchange`) queues it: it runs after the event is done and its changes applied (or not, if canceled), and
   * the undo history updated, as a separate transaction with its own `change` event. If `change` event listeners keep
   * calling `edit()` for more than 100 events in a row, `edit()` throws, as it is likely an infinite loop. Errors thrown
   * by queued callbacks are reported (like errors in event listeners), not thrown to the caller of the first `edit()`.
   *
   * With `init.mergePreviousUndo`, once the transaction is committed, it is merged with the previous transaction in the
   * undo history: `undo()` reverts both, and `redo()` re-applies both. Merged transactions can be merged again, e.g.
   * typing character by character. Nothing is merged if the undo history is empty, the transaction has no changes, or it
   * loads CSV or JSON.
   */
  edit(callback: (edit: SpreadsheetEdit) => void, init?: SpreadsheetEditInit | undefined): void {
    if (this.#transaction) {
      // Joins the current transaction.
      return this.#edit(callback, init, this.#loop);
    } else if (this.#committing) {
      const loop = this.#loop + 1;

      if (loop > CHANGE_EVENT_LOOP_LIMIT) {
        throw new Error(
          `edit() was called in "change" event listeners for more than ${CHANGE_EVENT_LOOP_LIMIT} events in a row, it is likely an infinite loop.`
        );
      }

      // Note: listeners called before the current listener will not know about this edit until its own `change` event.
      this.#queue.push({ callback, init, loop });

      return;
    }

    this.#commit(() => this.#edit(callback, init, 0));
    this.#drainQueue();
  }

  /** Runs `edit()` queued by `change` event listeners, including the ones queued meanwhile. */
  #drainQueue(): void {
    for (let entry; (entry = this.#queue.shift());) {
      const { callback, init, loop } = entry;

      try {
        this.#commit(() => this.#edit(callback, init, loop));
      } catch (error) {
        // The callback came from an event listener, report its error like an error thrown by an event listener.
        reportError(error);
      }
    }
  }

  #edit(callback: (edit: SpreadsheetEdit) => void, init: SpreadsheetEditInit | undefined, loop: number): void {
    let active = true;

    const functions: Record<keyof SpreadsheetEdit, Function> = {
      setValues: this.#setValues,
      setFormattings: this.#setFormattings,
      setBorder: this.#setBorder,
      setAllowedValues: this.#restrictToAllowedValues,
      mergeCells: this.#mergeCells,
      unmergeCells: this.#unmergeCells,
      loadCSV: this.#loadCSV,
      loadJSON: this.#loadJSON
    };

    const edit = Object.freeze(
      Object.fromEntries(
        Object.entries(functions).map(([name, fn]) => [
          name,
          (...args: any[]) => {
            if (!active) {
              throw new Error('The edit object can only be used inside the edit() callback.');
            }

            fn.apply(this, args);
          }
        ])
      )
    ) as SpreadsheetEdit;

    if (this.#transaction) {
      try {
        callback(edit);
      } finally {
        active = false;
      }

      return;
    }

    const transaction = (this.#transaction = { changes: [], load: false });

    try {
      callback(edit);
    } catch (error) {
      this.#rollback(transaction.changes);

      throw error;
    } finally {
      active = false;
      this.#transaction = undefined;
    }

    const { changes, load } = transaction;

    if (!changes.length) {
      return;
    }

    // The changes were applied to know what they are. Revert them, they are only applied if the event is not canceled.
    this.#apply([...changes].reverse(), true);

    const event = new SpreadsheetChangeEvent('change', { changes, load, spreadsheet: this });

    if (!this.#dispatchChange(event, loop)) {
      return;
    }

    this.#apply(changes, false);

    const previousVersion = this.#version;
    const version = mathRandomString();

    this.#version = version;

    if (load) {
      this.#history.clear();
    } else {
      const { lastUndo } = this.#history;
      const previous = init?.mergePreviousUndo && lastUndo && this.#undoTransactions.get(lastUndo);

      // Only consecutive transactions can be merged.
      previous && previous.version === previousVersion
        ? this.#history.push(
            this.#createUndo([...previous.changes, ...changes], previous.previousVersion, version),
            true
          )
        : this.#history.push(this.#createUndo(changes, previousVersion, version), false);
    }

    this.#committed(event, true);
  }

  #createUndo(changes: CellChange[], previousVersion: string, version: string): SpreadsheetUndo {
    const undo: SpreadsheetUndo = {
      undo: () =>
        this.#replay(changes, true, version, previousVersion)
          ? {
              redo: () =>
                this.#replay(changes, false, previousVersion, version)
                  ? this.#createUndo(changes, previousVersion, version)
                  : undefined
            }
          : undefined
    };

    this.#undoTransactions.set(undo, { changes, previousVersion, version });

    return undo;
  }

  /**
   * Dispatches a `change` event with the changes in the order they will be applied, then, unless canceled, reverts or
   * re-applies them and selects the changed cells.
   *
   * @param fromVersion Version the spreadsheet must be at.
   * @param toVersion Version of the spreadsheet afterward.
   * @returns `false` if nothing was done.
   */
  #replay(changes: CellChange[], isUndo: boolean, fromVersion: string, toVersion: string): boolean {
    // Every transaction goes to the undo history, the version always matches, unless called at the wrong time.
    if (this.#transaction || this.#version !== fromVersion) {
      return false;
    }

    const ordered = isUndo ? [...changes].reverse() : changes;
    const event = new SpreadsheetChangeEvent('change', { changes: ordered, load: false, spreadsheet: this });

    if (!this.#dispatchChange(event, 0)) {
      return false;
    }

    this.#apply(ordered, isUndo);
    this.#version = toVersion;
    this.#committed(event, false);
    this.#selectChangedCells(ordered);

    return true;
  }

  /**
   * Sets cells to the new (or previous, if `usePrevious`) state of the changes, in order, without recording them.
   */
  #apply(changes: CellChange[], usePrevious: boolean): void {
    // Low-level setters record into a scratch transaction, which is discarded.
    this.#transaction = { changes: [], load: false };

    try {
      for (const change of changes) {
        if (change.type === 'border') {
          this.#setStoredEdge(change.x, change.y, change.edge, usePrevious ? change.previousBorder : change.border);
        } else if (change.type === 'merge') {
          this.#setMerge(change.x, change.y, usePrevious ? change.previousMerge : change.merge);
        } else if (change.type === 'formatting') {
          this.#setFormatting(change.x, change.y, usePrevious ? change.previousFormatting : change.formatting);
        } else if (change.type === 'allowedValues') {
          this.#setAllowedValues(change.x, change.y, usePrevious ? change.previousAllowedValues : change.allowedValues);
        } else {
          this.#setValue(change.x, change.y, usePrevious ? change.previousValue : change.value);
        }
      }
    } finally {
      this.#transaction = undefined;
    }
  }

  /**
   * Reverts changes of a failed transaction, last change first.
   */
  #rollback(changes: SpreadsheetChange[]): void {
    for (const change of [...changes].reverse()) {
      if (change.type === 'border') {
        this.#setStoredEdge(change.x, change.y, change.edge, change.previousBorder);
      } else if (change.type === 'merge') {
        this.#setMerge(change.x, change.y, change.previousMerge);
      } else if (change.type === 'formatting') {
        this.#setFormatting(change.x, change.y, change.previousFormatting);
      } else if (change.type === 'allowedValues') {
        this.#setAllowedValues(change.x, change.y, change.previousAllowedValues);
      } else {
        this.#setValue(change.x, change.y, change.previousValue);
      }
    }
  }
}

export {
  type BorderEdges,
  type CellAlign,
  type CellAllowedValuesChange,
  type CellBorder,
  type CellBorderChange,
  type CellChange,
  type CellFormatting,
  type CellFormattingChange,
  type CellInput,
  type CellMerge,
  type CellMergeChange,
  type CellMergeSize,
  type CellNumberFormat,
  type CellUpdater,
  type CellValue,
  type CellValueChange,
  type FormattingInput,
  type FormattingUpdater,
  Spreadsheet,
  type SpreadsheetChange,
  type SpreadsheetCSVFiles,
  type SpreadsheetCSVFilesInput,
  type SpreadsheetEdit,
  type SpreadsheetEditInit,
  type SpreadsheetJSON,
  type SpreadsheetRedo,
  type SpreadsheetUndo,
  type ToCSVInit
};
