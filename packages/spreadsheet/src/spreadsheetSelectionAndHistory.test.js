import assert from 'node:assert/strict';
import { test } from 'node:test';

import { Spreadsheet } from './Spreadsheet.ts';
import { SpreadsheetSelection } from './SpreadsheetSelection.ts';

const toJSON = selection => JSON.parse(JSON.stringify(selection));

test('Spreadsheet#selection defaults to A1', () => {
  assert.deepEqual(toJSON(new Spreadsheet().selection), {
    activeCell: { column: 0, row: 0 },
    range: { left: 0, top: 0, right: 0, bottom: 0 }
  });
});

test('setting Spreadsheet#selection keeps the instance and dispatches selectionchange', () => {
  const spreadsheet = new Spreadsheet();
  const selection = new SpreadsheetSelection({ column: 1, row: 1 }, { left: 1, top: 1, right: 2, bottom: 3 });
  let count = 0;

  spreadsheet.addEventListener('selectionchange', () => count++);
  spreadsheet.selection = selection;

  assert.equal(spreadsheet.selection, selection);
  assert.equal(count, 1);

  spreadsheet.selection = new SpreadsheetSelection({ column: 1, row: 1 }, { left: 1, top: 1, right: 2, bottom: 3 });

  assert.equal(count, 1);
});

test('setting Spreadsheet#selection does not change the version', () => {
  const spreadsheet = new Spreadsheet();
  const { version } = spreadsheet;

  spreadsheet.selection = new SpreadsheetSelection({ column: 3, row: 4 });

  assert.equal(spreadsheet.version, version);
});

test('Spreadsheet#selection is clamped and covers merged cells', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.mergeCells(1, 1, 2, 2));
  spreadsheet.selection = new SpreadsheetSelection({ column: 2, row: 2 }, { left: 2, top: 2, right: 10, bottom: 2 });

  assert.deepEqual(toJSON(spreadsheet.selection), {
    activeCell: { column: 1, row: 1 },
    range: { left: 1, top: 1, right: 4, bottom: 2 }
  });
});

test('Spreadsheet#selection keeps an active cell in the middle of the range', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.selection = new SpreadsheetSelection({ column: 1, row: 1 }, { left: 0, top: 0, right: 2, bottom: 2 });

  assert.deepEqual(toJSON(spreadsheet.selection), {
    activeCell: { column: 1, row: 1 },
    range: { left: 0, top: 0, right: 2, bottom: 2 }
  });
});

test('Spreadsheet#selection expands when merging cells under it', () => {
  const spreadsheet = new Spreadsheet();
  let count = 0;

  spreadsheet.selection = new SpreadsheetSelection({ column: 2, row: 2 });
  spreadsheet.addEventListener('selectionchange', () => count++);
  spreadsheet.edit(edit => edit.mergeCells(1, 1, 3, 3));

  assert.deepEqual(toJSON(spreadsheet.selection), {
    activeCell: { column: 1, row: 1 },
    range: { left: 1, top: 1, right: 3, bottom: 3 }
  });
  assert.equal(count, 1);
});

test('Spreadsheet#undo() and redo() revert, re-apply and select the changed cells', async () => {
  const spreadsheet = new Spreadsheet();
  let historyChangeCount = 0;

  spreadsheet.addEventListener('historychange', () => historyChangeCount++);

  assert.equal(spreadsheet.canUndo, false);
  assert.equal(spreadsheet.undo(), false);
  assert.equal(spreadsheet.redo(), false);

  spreadsheet.edit(edit => edit.setValues(1, 2, undefined, undefined, [['a', 'b']]));
  await Promise.resolve();

  assert.equal(spreadsheet.canUndo, true);
  assert.equal(spreadsheet.canRedo, false);
  assert.equal(historyChangeCount, 1);

  assert.equal(spreadsheet.undo(), true);
  await Promise.resolve();

  assert.deepEqual(spreadsheet.getValues(1, 2, 2, 1), [['', '']]);
  assert.equal(spreadsheet.canUndo, false);
  assert.equal(spreadsheet.canRedo, true);
  assert.equal(historyChangeCount, 2);
  assert.deepEqual(toJSON(spreadsheet.selection), {
    activeCell: { column: 1, row: 2 },
    range: { left: 1, top: 2, right: 2, bottom: 2 }
  });

  spreadsheet.selection = new SpreadsheetSelection({ column: 0, row: 0 });

  assert.equal(spreadsheet.redo(), true);
  assert.deepEqual(spreadsheet.getValues(1, 2, 2, 1), [['a', 'b']]);
  assert.deepEqual(toJSON(spreadsheet.selection), {
    activeCell: { column: 1, row: 2 },
    range: { left: 1, top: 2, right: 2, bottom: 2 }
  });
});
