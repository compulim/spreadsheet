import assert from 'node:assert/strict';
import { test } from 'node:test';

import { Spreadsheet } from './Spreadsheet.ts';

test('undo and redo a transaction merged with the previous undo', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['keep']]));

  const version = spreadsheet.version;

  spreadsheet.edit(edit => edit.setValues(0, 1, [['a']]));
  spreadsheet.edit(edit => edit.setValues(0, 2, [['b']]), { mergePreviousUndo: true });
  spreadsheet.edit(edit => edit.setFormattings(0, 1, [[{ bold: true }]]), { mergePreviousUndo: true });

  const mergedVersion = spreadsheet.version;

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'keep');
  assert.equal(spreadsheet.getValue(0, 1), undefined);
  assert.equal(spreadsheet.getValue(0, 2), undefined);
  assert.equal(spreadsheet.getFormattings(0, 1, 1, 1)[0][0].bold, false);
  assert.equal(spreadsheet.version, version);
  assert.equal(spreadsheet.canUndo, true);

  assert.equal(spreadsheet.redo(), true);
  assert.equal(spreadsheet.getValue(0, 1), 'a');
  assert.equal(spreadsheet.getValue(0, 2), 'b');
  assert.equal(spreadsheet.getFormattings(0, 1, 1, 1)[0][0].bold, true);
  assert.equal(spreadsheet.version, mergedVersion);
  assert.equal(spreadsheet.canRedo, false);

  // Undo and redo again, the redo returns a merged undo.
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 1), undefined);
  assert.equal(spreadsheet.redo(), true);
  assert.equal(spreadsheet.getValue(0, 2), 'b');

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.canUndo, false);
});

test('undo of a merged transaction dispatches a single change event with all changes', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const events = [];

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.edit(edit => edit.setValues(1, 0, [['b']]), { mergePreviousUndo: true });
  spreadsheet.addEventListener('change', ({ changes }) => events.push(changes.map(({ x }) => x)));
  spreadsheet.undo();

  assert.deepEqual(events, [[1, 0]]);
});

test('a canceled transaction is not merged with the previous undo', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const handleChange = event => event.preventDefault();

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.edit(edit => edit.setValues(0, 1, [['b']]));
  spreadsheet.addEventListener('change', handleChange);
  spreadsheet.edit(edit => edit.setValues(0, 2, [['c']]), { mergePreviousUndo: true });
  spreadsheet.removeEventListener('change', handleChange);

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(0, 1), undefined);
  assert.equal(spreadsheet.canUndo, true);
});

test('a transaction throwing is not merged with the previous undo', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.edit(edit => edit.setValues(0, 1, [['b']]));
  assert.throws(() =>
    spreadsheet.edit(
      edit => {
        edit.setValues(0, 2, [['c']]);
        throw new Error('Failed.');
      },
      { mergePreviousUndo: true }
    )
  );

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(0, 1), undefined);
});

test('merging without a previous undo adds the transaction to the undo history', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]), { mergePreviousUndo: true });

  assert.equal(spreadsheet.canUndo, true);
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.canUndo, false);
});

test('merging after an undo merges with the transaction before it and clears the redo', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.edit(edit => edit.setValues(0, 1, [['b']]));
  spreadsheet.undo();
  spreadsheet.edit(edit => edit.setValues(0, 2, [['c']]), { mergePreviousUndo: true });

  assert.equal(spreadsheet.canRedo, false);
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.getValue(0, 2), undefined);
  assert.equal(spreadsheet.canUndo, false);
});

test('the undo returned by a merged transaction only reverts the transaction', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  const undo = spreadsheet.edit(edit => edit.setValues(0, 1, [['b']]), { mergePreviousUndo: true });

  undo.undo();

  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(0, 1), undefined);
});
