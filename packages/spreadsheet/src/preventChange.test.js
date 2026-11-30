import assert from 'node:assert/strict';
import { test } from 'node:test';

import { Worksheet } from './Worksheet.ts';
import { WorksheetSelection } from './WorksheetSelection.ts';

const toJSON = value => JSON.parse(JSON.stringify(value));

test('calling preventDefault() on the change event reverts the transaction', async () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  worksheet.edit(edit => edit.setValue(0, 0, 'keep'));

  const json = toJSON(worksheet.toJSON());
  const { version } = worksheet;
  let historyChangeCount = 0;

  await Promise.resolve();
  worksheet.addEventListener('historychange', () => historyChangeCount++);

  const handleChange = event => event.preventDefault();

  worksheet.addEventListener('change', handleChange);

  const undo = worksheet.edit(edit => {
    edit.setValues([['a', 'b']], 1, 1);
    edit.setFormattings([[{ bold: true }]], 1, 1);
    edit.setBorder({ x: 1, y: 1, width: 2, height: 1 }, new Set(['top']), true);
    edit.mergeCells(2, 2, 2, 2);
    edit.setAllowedValues(3, 3, ['x']);
  });

  await Promise.resolve();

  assert.deepEqual(toJSON(worksheet.toJSON()), json);
  assert.equal(worksheet.version, version);
  assert.equal(historyChangeCount, 0);

  // The history only has the first edit.
  worksheet.removeEventListener('change', handleChange);
  assert.equal(worksheet.undo(), true);
  assert.equal(worksheet.canUndo, false);
  assert.equal(worksheet.getValue(0, 0), undefined);

  // The returned undo does nothing.
  worksheet.redo();
  undo.undo();
  assert.equal(worksheet.getValue(0, 0), 'keep');
});

test('calling preventDefault() on the change event does not adjust the selection for merged cells', () => {
  const worksheet = new Worksheet();
  let count = 0;

  worksheet.selection = new WorksheetSelection({ column: 2, row: 2 });
  worksheet.addEventListener('change', event => event.preventDefault());
  worksheet.addEventListener('selectionchange', () => count++);
  worksheet.edit(edit => edit.mergeCells(1, 1, 3, 3));

  assert.deepEqual(worksheet.getMerges(), []);
  assert.deepEqual(toJSON(worksheet.selection), {
    activeCell: { column: 2, row: 2 },
    range: { left: 2, top: 2, right: 2, bottom: 2 }
  });
  assert.equal(count, 0);
});

test('calling preventDefault() on the change event of undo and redo cancels them', () => {
  const worksheet = new Worksheet();
  let prevent = false;

  worksheet.addEventListener('change', event => prevent && event.preventDefault());
  worksheet.edit(edit => edit.setValue(0, 0, 'a'));

  const { version } = worksheet;

  prevent = true;

  assert.equal(worksheet.undo(), false);
  assert.equal(worksheet.getValue(0, 0), 'a');
  assert.equal(worksheet.version, version);
  assert.equal(worksheet.canUndo, true);
  assert.equal(worksheet.canRedo, false);

  prevent = false;

  assert.equal(worksheet.undo(), true);
  assert.equal(worksheet.getValue(0, 0), undefined);

  const undoneVersion = worksheet.version;

  prevent = true;

  assert.equal(worksheet.redo(), false);
  assert.equal(worksheet.getValue(0, 0), undefined);
  assert.equal(worksheet.version, undoneVersion);
  assert.equal(worksheet.canUndo, false);
  assert.equal(worksheet.canRedo, true);

  prevent = false;

  assert.equal(worksheet.redo(), true);
  assert.equal(worksheet.getValue(0, 0), 'a');
});

test('calling preventDefault() on the change event of loading does not clear the history', () => {
  const worksheet = new Worksheet();

  worksheet.edit(edit => edit.setValue(0, 0, 'a'));
  worksheet.addEventListener('change', event => event.preventDefault());
  worksheet.edit(edit => edit.loadCSV('x,y'));

  assert.equal(worksheet.getValue(0, 0), 'a');
  assert.equal(worksheet.getValue(1, 0), undefined);
  assert.equal(worksheet.canUndo, true);
});
