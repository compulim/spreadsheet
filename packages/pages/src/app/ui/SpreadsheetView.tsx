import { SpreadsheetSelection } from '@compulim/spreadsheet';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { KeyboardEvent as ReactKeyboardEvent } from 'react';
import { download } from '../download.ts';
import { formatValue } from '../formatValue.ts';
import { getColumnName } from '../getColumnName.ts';
import { parseHighlight, stringifyHighlight } from '../highlight.ts';
import { HIGHLIGHTS } from '../highlights.ts';
import { inferValue } from '../inferValue.ts';
import { cellsToPNG } from '../printCells.ts';
import { toCSVZipEntries } from '../workbook/private/csvZipEntries.ts';
import type { Workbook } from '../workbook/Workbook.ts';
import { createZip } from '../zip.ts';
import { AllowedValuesDialog } from './AllowedValuesDialog.tsx';
import { Toolbar } from './Toolbar.tsx';
import { useWorkbookContext } from './WorkbookProvider.tsx';
import type { BorderPreset, CellStyle, ToolbarActions, ToolbarState } from './Toolbar.tsx';
import type {
  BorderEdges,
  CellAlign,
  CellFormatting,
  CellNumberFormat,
  CellValue,
  FormattingUpdater,
  Spreadsheet,
  SpreadsheetApp,
  SpreadsheetInputEvent
} from '@compulim/spreadsheet';

/**
 * Number of leading rows and columns that are frozen on screen, and protected from changes, when freeze panes is on.
 * Change these to freeze a different range, e.g. 2 header rows and 1 ID column.
 */
const FROZEN_ROW_COUNT = 1;
const FROZEN_COLUMN_COUNT = 1;

const ALIGNS: readonly CellAlign[] = ['left', 'center', 'right'];
const FORMATS: readonly CellNumberFormat[] = ['currency', 'percent', 'date', 'datetime', 'duration'];
const STYLES: readonly CellStyle[] = ['bold', 'italic', 'underline', 'strikethrough'];

function isTextField(target: EventTarget | null) {
  return (
    target instanceof HTMLInputElement ||
    target instanceof HTMLTextAreaElement ||
    (target instanceof HTMLElement && target.isContentEditable)
  );
}

/**
 * Whether the predicate holds for the formatting of every contentful cell in the selection.
 * If the selection has no contentful cells, checks the active cell instead.
 */
function isFormattingAppliedToSelection(
  spreadsheet: Spreadsheet,
  predicate: (formatting: CellFormatting | undefined) => boolean
) {
  const { activeCell, range } = spreadsheet.selection;
  const usedSize = spreadsheet.getUsedSize();
  // Cells after the last used row/column are empty, skip them so selecting all cells is fast.
  const right = Math.min(range.right, usedSize.width - 1);
  const bottom = Math.min(range.bottom, usedSize.height - 1);
  const formattings =
    right >= range.left && bottom >= range.top
      ? spreadsheet.getFormattings(range.left, range.top, right - range.left + 1, bottom - range.top + 1)
      : [];
  let hasContent = false;

  for (let row = range.top; row <= bottom; row++) {
    for (let column = range.left; column <= right; column++) {
      if ((spreadsheet.getValue(column, row) ?? '') !== '') {
        hasContent = true;

        if (!predicate(formattings[row - range.top]?.[column - range.left])) {
          return false;
        }
      }
    }
  }

  return hasContent || predicate(spreadsheet.getFormattings(activeCell.column, activeCell.row, 1, 1)[0]![0]);
}

/** Whether any selected cell has allowed values. */
function hasAllowedValuesInSelection(spreadsheet: Spreadsheet) {
  const { left, top, right, bottom } = spreadsheet.selection.range;

  for (let row = top; row <= bottom; row++) {
    for (let column = left; column <= right; column++) {
      if (spreadsheet.getAllowedValues(column, row)) {
        return true;
      }
    }
  }

  return false;
}

/** Whether every selected cell is in a merged cell. */
function isSelectionMerged(spreadsheet: Spreadsheet) {
  const { left, top, right, bottom } = spreadsheet.selection.range;
  let covered = 0;

  for (const { x, y, width, height } of spreadsheet.getMerges(left, top, right - left + 1, bottom - top + 1)) {
    covered +=
      (Math.min(x + width - 1, right) - Math.max(x, left) + 1) *
      (Math.min(y + height - 1, bottom) - Math.max(y, top) + 1);
  }

  // Merged cells never overlap, so all cells are merged if they cover the whole selection.
  return covered === (right - left + 1) * (bottom - top + 1);
}

type SpreadsheetViewProps = {
  /** Called when the user asks to open a file. */
  onOpen: () => void;
  /** Called when the user asks to save the workbook, `multiple` to save in "multiple CSV files" format. */
  onSaveZip: (multiple: boolean) => void;
  /** The workbook containing `spreadsheet`. */
  workbook: Workbook;
  /** The spreadsheet to show and edit. */
  spreadsheet: Spreadsheet | undefined;
};

/**
 * A spreadsheet, with its toolbar, editing a copy of `spreadsheet`. Loads the JSON of the spreadsheet from `WorkbookProvider`
 * when mounted, and saves it back when unmounted.
 */
function SpreadsheetView({ onOpen, onSaveZip, workbook, spreadsheet: activeSpreadsheet }: SpreadsheetViewProps) {
  /** The `<spreadsheet-app>`, editing a copy of the spreadsheet. */
  const elementRef = useRef<SpreadsheetApp | undefined>(undefined);

  if (!elementRef.current) {
    elementRef.current = document.createElement('spreadsheet-app') as SpreadsheetApp;
    elementRef.current.setAttribute('locked-column-count', String(FROZEN_COLUMN_COUNT));
    elementRef.current.setAttribute('locked-row-count', String(FROZEN_ROW_COUNT));
  }

  const element = elementRef.current;

  const [freezePanes, setFreezePanes] = useState(false);
  const [status, setStatus] = useState('');
  /** Props of the allowed values dialog, `undefined` if the dialog is closed. */
  const [allowedValuesDialog, setAllowedValuesDialog] = useState<
    { canRemove: boolean; initialAllowEmpty: boolean; initialText: string; target: string } | undefined
  >();
  /** Bumped when the spreadsheet of `element`, or its selection, changes. */
  const [revision, setRevision] = useState(0);

  const { getSpreadsheetJSON, setSpreadsheetJSON } = useWorkbookContext();
  const gridContainerRef = useRef<HTMLDivElement>(null);
  const freezePanesRef = useRef(freezePanes);
  // Menus return focus to the grid after closing.
  const returnFocusRef = useRef<HTMLElement>(element);
  const statusTimeoutRef = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);

  freezePanesRef.current = freezePanes;

  const refresh = useCallback(() => setRevision(revision => revision + 1), []);

  const showStatus = useCallback((message: string) => {
    clearTimeout(statusTimeoutRef.current);
    setStatus(message);
    statusTimeoutRef.current = setTimeout(() => setStatus(''), 4000);
  }, []);

  useEffect(() => () => clearTimeout(statusTimeoutRef.current), []);

  useEffect(() => {
    gridContainerRef.current?.replaceChildren(element);
  }, [element]);

  useEffect(() => {
    const spreadsheet = element.spreadsheet;
    const handleLockEdit = () => showStatus('Frozen cells cannot be edited.');
    // Protects the frozen cells by canceling any change to them, e.g. formatting, merging, undo and redo.
    const handleBeforeInput = (event: Event) => {
      const { changes, load } = event as SpreadsheetInputEvent;

      if (
        freezePanesRef.current &&
        !load &&
        changes.some(({ x, y }) => x < FROZEN_COLUMN_COUNT || y < FROZEN_ROW_COUNT)
      ) {
        event.preventDefault();
        showStatus('Frozen cells cannot be changed.');
      }
    };

    spreadsheet.addEventListener('input', refresh);
    spreadsheet.addEventListener('selectionchange', refresh);
    spreadsheet.addEventListener('historychange', refresh);
    element.addEventListener('beforeinput', handleBeforeInput);
    element.addEventListener('lockedit', handleLockEdit);

    return () => {
      spreadsheet.removeEventListener('input', refresh);
      spreadsheet.removeEventListener('selectionchange', refresh);
      spreadsheet.removeEventListener('historychange', refresh);
      element.removeEventListener('beforeinput', handleBeforeInput);
      element.removeEventListener('lockedit', handleLockEdit);
    };
  }, [element, refresh, showStatus]);

  // Loads the spreadsheet from the provider when mounted, and saves it back when unmounted.
  useEffect(() => {
    if (!activeSpreadsheet) {
      return;
    }

    const json = getSpreadsheetJSON(activeSpreadsheet);

    element.spreadsheet.edit(edit => edit.loadJSON(json));

    // Fires "selectionchange", which refreshes the toolbar.
    element.spreadsheet.selection = new SpreadsheetSelection({ column: 0, row: 0 });
    element.focus();

    return () => setSpreadsheetJSON(activeSpreadsheet, element.spreadsheet.toJSON());
  }, [activeSpreadsheet, element, getSpreadsheetJSON, setSpreadsheetJSON]);

  const saveZip = useCallback(
    (multiple: boolean) => {
      // Saves to the provider first, so the ZIP includes the latest changes of this spreadsheet.
      activeSpreadsheet && setSpreadsheetJSON(activeSpreadsheet, element.spreadsheet.toJSON());
      onSaveZip(multiple);
    },
    [activeSpreadsheet, element, onSaveZip, setSpreadsheetJSON]
  );

  useEffect(() => {
    element.toggleAttribute('locked', freezePanes);
  }, [element, freezePanes]);

  const formatSelection = useCallback(
    (updater: FormattingUpdater) => {
      const spreadsheet = element.spreadsheet;
      const { left, top, right, bottom } = spreadsheet.selection.range;

      spreadsheet.edit(edit => edit.setFormattings(left, top, right - left + 1, bottom - top + 1, updater));
      refresh();
      element.focus();
    },
    [element, refresh]
  );

  const toggleAlign = useCallback(
    (align: CellAlign) => {
      // Toggling a pushed alignment goes back to the default (type-based) alignment.
      const nextAlign = isFormattingAppliedToSelection(element.spreadsheet, formatting => formatting?.align === align)
        ? undefined
        : align;

      formatSelection(formatting => ({ ...formatting, align: nextAlign }));
    },
    [element, formatSelection]
  );

  const toggleStyle = useCallback(
    (style: CellStyle) => {
      const value = !isFormattingAppliedToSelection(element.spreadsheet, formatting => !!formatting?.[style]);

      formatSelection(formatting => ({ ...formatting, [style]: value }));
    },
    [element, formatSelection]
  );

  const mergeSelection = useCallback(() => {
    const spreadsheet = element.spreadsheet;
    const { left, top, right, bottom } = spreadsheet.selection.range;

    // Merging or unmerging frozen cells is canceled by the "beforeinput" event handler.
    if (isSelectionMerged(spreadsheet)) {
      // Unmerges only if all selected cells are merged, otherwise merges all of them.
      spreadsheet.edit(edit =>
        spreadsheet
          .getMerges(left, top, right - left + 1, bottom - top + 1)
          .forEach(({ x, y }) => edit.unmergeCells(x, y))
      );

      // Keeps all cells of the unmerged cells selected, the selection may be only the merged cell itself.
      spreadsheet.selection = new SpreadsheetSelection({ column: left, row: top }, { left, top, right, bottom });
    } else {
      spreadsheet.edit(edit => edit.mergeCells(left, top, right - left + 1, bottom - top + 1));
    }

    refresh();
    element.focus();
  }, [element, refresh]);

  const undoOrRedo = useCallback(
    (action: 'undo' | 'redo') => {
      element.spreadsheet[action]() && refresh();
      element.focus();
    },
    [element, refresh]
  );

  const setBorder = useCallback(
    (preset: BorderPreset) => {
      const spreadsheet = element.spreadsheet;
      const { left, top, right, bottom } = spreadsheet.selection.range;
      const width = right - left + 1;
      const height = bottom - top + 1;

      spreadsheet.edit(edit => {
        if (preset === 'all' || preset === 'none') {
          edit.setBorder(left, top, width, height, new Set(['outside', 'inside']), preset === 'all');
        } else {
          edit.setBorder(left, top, width, height, new Set([preset as BorderEdges]));
        }
      });

      refresh();
      element.focus();
    },
    [element, refresh]
  );

  const saveCSV = useCallback(
    async (multiple: boolean) => {
      const name = workbook.getSpreadsheetName(activeSpreadsheet!)!;

      if (!multiple) {
        // Byte order mark so Excel recognizes the file as UTF-8.
        download(new Blob(['\ufeff', element.spreadsheet.toCSV()], { type: 'text/csv' }), `${name}.csv`);

        return;
      }

      try {
        download(
          new Blob([(await createZip(toCSVZipEntries(name, element.spreadsheet, true))) as BlobPart], {
            type: 'application/zip'
          }),
          `${name}.zip`
        );
      } catch (error) {
        alert(`Failed to save sheet: ${(error as Error).message}`);
      }
    },
    [activeSpreadsheet, element, workbook]
  );

  const printSelection = useCallback(async () => {
    const spreadsheet = element.spreadsheet;
    const { left, top, right, bottom } = spreadsheet.selection.range;
    const rows = spreadsheet.getValues(left, top, right - left + 1, bottom - top + 1);

    try {
      const getBorder = (column: number, row: number) =>
        left + column >= 0 &&
        top + row >= 0 &&
        left + column < spreadsheet.columnCount &&
        top + row < spreadsheet.rowCount
          ? spreadsheet.getBorder(left + column, top + row)
          : undefined;

      const columnWidths: number[] = [];

      for (let column = left; column <= right; column++) {
        columnWidths.push(spreadsheet.getColumnWidth(column));
      }

      const formattings = spreadsheet.getFormattings(left, top, right - left + 1, bottom - top + 1);
      /** Column and row spans of merged cells, keyed by `row,column`, 0 for cells not in the first column or row. */
      const spans = new Map<string, { columns: number; rows: number }>();

      // The selection always covers whole merged cells.
      for (const merge of spreadsheet.getMerges(left, top, right - left + 1, bottom - top + 1)) {
        for (let row = merge.y; row < merge.y + merge.height; row++) {
          for (let column = merge.x; column < merge.x + merge.width; column++) {
            spans.set(`${row - top},${column - left}`, {
              columns: column === merge.x ? merge.width : 0,
              rows: row === merge.y ? merge.height : 0
            });
          }
        }
      }

      const getColumnSpan = (column: number, row: number) => spans.get(`${row},${column}`)?.columns ?? 1;
      const getRowSpan = (column: number, row: number) => spans.get(`${row},${column}`)?.rows ?? 1;
      const getFormatting = (column: number, row: number) => formattings[row]?.[column];

      download(
        await cellsToPNG(rows, { columnWidths, getBorder, getColumnSpan, getFormatting, getRowSpan }),
        `${workbook.getSpreadsheetName(activeSpreadsheet!)}.png`
      );
    } catch (error) {
      alert(`Failed to print selected cells: ${(error as Error).message}`);
    }
  }, [activeSpreadsheet, element, workbook]);

  const editAllowedValues = useCallback(() => {
    const spreadsheet = element.spreadsheet;
    const { left, top, right, bottom } = spreadsheet.selection.range;
    const { column, row } = spreadsheet.selection.activeCell;
    const topLeft = `${getColumnName(left)}${top + 1}`;

    // Saving would be canceled by the "beforeinput" event handler, so the dialog is not opened for frozen cells.
    // Frozen cells are the leading rows and columns, the top-left cell is frozen if any selected cell is frozen.
    if (freezePanesRef.current && (left < FROZEN_COLUMN_COUNT || top < FROZEN_ROW_COUNT)) {
      showStatus('Frozen cells cannot be changed.');
      element.focus();

      return;
    }

    const allowedValues = spreadsheet.getAllowedValues(column, row) ?? [];

    setAllowedValuesDialog({
      canRemove: hasAllowedValuesInSelection(spreadsheet),
      initialAllowEmpty: allowedValues.includes(''),
      initialText: allowedValues
        .filter(value => value !== '')
        .map(formatValue)
        .join('\n'),
      target: left === right && top === bottom ? topLeft : `${topLeft}:${getColumnName(right)}${bottom + 1}`
    });
  }, [element, showStatus]);

  /** Sets the allowed values of every selected cell, or removes them if `null`. */
  const setAllowedValuesOfSelection = useCallback(
    (values: readonly CellValue[] | null) => {
      const spreadsheet = element.spreadsheet;
      const { left, top, right, bottom } = spreadsheet.selection.range;

      spreadsheet.edit(edit => {
        for (let row = top; row <= bottom; row++) {
          for (let column = left; column <= right; column++) {
            edit.setAllowedValues(column, row, values);
          }
        }
      });

      setAllowedValuesDialog(undefined);
      refresh();
      element.focus();
    },
    [element, refresh]
  );

  const handleAllowedValuesClose = useCallback(() => {
    setAllowedValuesDialog(undefined);
    element.focus();
  }, [element]);

  const handleAllowedValuesRemove = useCallback(() => setAllowedValuesOfSelection(null), [setAllowedValuesOfSelection]);

  const handleAllowedValuesSave = useCallback(
    (text: string, allowEmpty: boolean) => {
      const values = text
        .split(/\r?\n/u)
        .map(line => line.trim())
        .filter(Boolean)
        .map(inferValue);

      // Saving no values removes the allowed values, so the cells can be edited freely again. The empty value goes first.
      setAllowedValuesOfSelection(values.length ? [...(allowEmpty ? [''] : []), ...values] : null);
    },
    [setAllowedValuesOfSelection]
  );

  const handleFreezePanesChange = useCallback(
    (nextFreezePanes: boolean) => {
      setFreezePanes(nextFreezePanes);
      element.focus();
    },
    [element]
  );

  const toolbarActions = useMemo<ToolbarActions>(
    () => ({
      editAllowedValues,
      merge: mergeSelection,
      open: onOpen,
      print: printSelection,
      redo: () => undoOrRedo('redo'),
      saveCSV,
      saveZip,
      setAlign: align => formatSelection(formatting => ({ ...formatting, align })),
      setBorder,
      setFreezePanes: handleFreezePanesChange,
      setFormat: format => formatSelection(formatting => ({ ...formatting, format })),
      setHighlight: highlight =>
        formatSelection(formatting => ({ ...formatting, highlight: parseHighlight(highlight) })),
      toggleStyle,
      undo: () => undoOrRedo('undo'),
      unformat: () => formatSelection(() => null)
    }),
    [
      editAllowedValues,
      formatSelection,
      handleFreezePanesChange,
      mergeSelection,
      onOpen,
      printSelection,
      saveCSV,
      saveZip,
      setBorder,
      toggleStyle,
      undoOrRedo
    ]
  );

  const handleGridKeyDown = useCallback(
    (event: ReactKeyboardEvent<HTMLDivElement>) => {
      if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && !isTextField(event.target)) {
        const action = {
          b: () => toggleStyle('bold'),
          i: () => toggleStyle('italic'),
          u: () => toggleStyle('underline'),
          l: () => toggleAlign('left'),
          e: () => toggleAlign('center'),
          r: () => toggleAlign('right'),
          m: mergeSelection
        }[event.key.toLowerCase()];

        if (action) {
          event.preventDefault();
          action();
        }
      }
    },
    [mergeSelection, toggleAlign, toggleStyle]
  );

  const toolbarState = useMemo<ToolbarState>(() => {
    // `revision` is bumped when the spreadsheet or its selection changes.
    void revision;

    const spreadsheet = element.spreadsheet;
    const { left, top, right, bottom } = spreadsheet.selection.range;
    const { column, row } = spreadsheet.selection.activeCell;
    const topLeft = `${getColumnName(left)}${top + 1}`;
    const isApplied = (predicate: (formatting: CellFormatting | undefined) => boolean) =>
      isFormattingAppliedToSelection(spreadsheet, predicate);

    return {
      align: ALIGNS.find(align => isApplied(formatting => formatting?.align === align)),
      allowedValues: !!spreadsheet.getAllowedValues(column, row),
      canRedo: spreadsheet.canRedo,
      canUndo: spreadsheet.canUndo,
      freezePanes,
      format: FORMATS.find(format => isApplied(formatting => formatting?.format === format)),
      highlight: HIGHLIGHTS.find(({ value }) =>
        isApplied(
          formatting =>
            !!formatting?.highlight && stringifyHighlight(formatting.highlight).toLowerCase() === value.toLowerCase()
        )
      )?.value,
      merged: isSelectionMerged(spreadsheet),
      nameBox: left === right && top === bottom ? topLeft : `${topLeft}:${getColumnName(right)}${bottom + 1}`,
      status,
      styles: Object.fromEntries(
        STYLES.map(style => [style, isApplied(formatting => !!formatting?.[style])])
      ) as Record<CellStyle, boolean>,
      valueBox: formatValue(spreadsheet.getValue(column, row))
    };
  }, [element, freezePanes, revision, status]);

  return (
    <div className="spreadsheet">
      <div className="spreadsheet__header">
        <Toolbar actions={toolbarActions} returnFocusRef={returnFocusRef} state={toolbarState} />
      </div>
      <div className="grid-container" onKeyDown={handleGridKeyDown} ref={gridContainerRef} />
      {allowedValuesDialog && (
        <AllowedValuesDialog
          {...allowedValuesDialog}
          onClose={handleAllowedValuesClose}
          onRemove={handleAllowedValuesRemove}
          onSave={handleAllowedValuesSave}
          returnFocusRef={returnFocusRef}
        />
      )}
    </div>
  );
}

export { SpreadsheetView, type SpreadsheetViewProps };
