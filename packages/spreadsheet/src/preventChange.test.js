import assert from 'node:assert/strict';
import { test } from 'node:test';

import { Spreadsheet } from './Spreadsheet.ts';
import { SpreadsheetSelection } from './SpreadsheetSelection.ts';

const toJSON = value => JSON.parse(JSON.stringify(value));

test('calling preventDefault() on the change event reverts the transaction', async () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setValue(0, 0, 'keep'));

  const json = toJSON(spreadsheet.toJSON());
  const { version } = spreadsheet;
  let historyChangeCount = 0;

  await Promise.resolve();
  spreadsheet.addEventListener('historychange', () => historyChangeCount++);

  const handleChange = event => event.preventDefault();

  spreadsheet.addEventListener('change', handleChange);

  const undo = spreadsheet.edit(edit => {
    edit.setValues([['a', 'b']], 1, 1);
    edit.setFormattings([[{ bold: true }]], 1, 1);
    edit.setBorder({ x: 1, y: 1, width: 2, height: 1 }, new Set(['top']), true);
    edit.mergeCells(2, 2, 2, 2);
    edit.setAllowedValues(3, 3, ['x']);
  });

  await Promise.resolve();

  assert.deepEqual(toJSON(spreadsheet.toJSON()), json);
  assert.equal(spreadsheet.version, version);
  assert.equal(historyChangeCount, 0);

  // The history only has the first edit.
  spreadsheet.removeEventListener('change', handleChange);
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.canUndo, false);
  assert.equal(spreadsheet.getValue(0, 0), undefined);

  // The returned undo does nothing.
  spreadsheet.redo();
  undo.undo();
  assert.equal(spreadsheet.getValue(0, 0), 'keep');
});

test('calling preventDefault() on the change event does not adjust the selection for merged cells', () => {
  const spreadsheet = new Spreadsheet();
  let count = 0;

  spreadsheet.selection = new SpreadsheetSelection({ column: 2, row: 2 });
  spreadsheet.addEventListener('change', event => event.preventDefault());
  spreadsheet.addEventListener('selectionchange', () => count++);
  spreadsheet.edit(edit => edit.mergeCells(1, 1, 3, 3));

  assert.deepEqual(spreadsheet.getMerges(), []);
  assert.deepEqual(toJSON(spreadsheet.selection), {
    activeCell: { column: 2, row: 2 },
    range: { left: 2, top: 2, right: 2, bottom: 2 }
  });
  assert.equal(count, 0);
});

test('calling preventDefault() on the change event of undo and redo cancels them', () => {
  const spreadsheet = new Spreadsheet();
  let prevent = false;

  spreadsheet.addEventListener('change', event => prevent && event.preventDefault());
  spreadsheet.edit(edit => edit.setValue(0, 0, 'a'));

  const { version } = spreadsheet;

  prevent = true;

  assert.equal(spreadsheet.undo(), false);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.version, version);
  assert.equal(spreadsheet.canUndo, true);
  assert.equal(spreadsheet.canRedo, false);

  prevent = false;

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), undefined);

  const undoneVersion = spreadsheet.version;

  prevent = true;

  assert.equal(spreadsheet.redo(), false);
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.version, undoneVersion);
  assert.equal(spreadsheet.canUndo, false);
  assert.equal(spreadsheet.canRedo, true);

  prevent = false;

  assert.equal(spreadsheet.redo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
});

test('calling preventDefault() on the change event of loading does not clear the history', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.setValue(0, 0, 'a'));
  spreadsheet.addEventListener('change', event => event.preventDefault());
  spreadsheet.edit(edit => edit.loadCSV('x,y'));

  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(1, 0), undefined);
  assert.equal(spreadsheet.canUndo, true);
});
