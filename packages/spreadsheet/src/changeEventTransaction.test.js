import assert from 'node:assert/strict';
import { test } from 'node:test';

import { Spreadsheet } from './Spreadsheet.ts';

test('editing the transaction of the change event joins the transaction', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const changeCounts = [];
  let changeEventCount = 0;

  spreadsheet.addEventListener('change', ({ changes }) => {
    changeEventCount++;
    changeCounts.push(changes.length);
  });
  spreadsheet.addEventListener(
    'change',
    event => {
      event.transaction.setValues(1, 1, [['abc']]);
      event.transaction.setFormattings(1, 1, [[{ bold: true }]]);
    },
    { once: true }
  );
  spreadsheet.addEventListener('change', ({ changes }) => changeCounts.push(changes.length));

  const undo = spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  // The listener called before does not know there are new changes, the listener called afterward does.
  assert.deepEqual(changeCounts, [1, 3]);
  assert.equal(changeEventCount, 1);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(1, 1), 'abc');
  assert.equal(spreadsheet.getFormattings(1, 1, 1, 1)[0][0].bold, true);

  // Undo reverts the whole transaction, including the new changes.
  const redo = undo.undo();

  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
  assert.equal(spreadsheet.getFormattings(1, 1, 1, 1)[0][0].bold, false);

  redo.redo();

  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(1, 1), 'abc');
});

test('undo history considers changes made through the transaction of the change event', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.addEventListener('change', event => event.transaction.setValues(1, 1, [['abc']]), { once: true });
  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
  assert.equal(spreadsheet.canUndo, false);

  assert.equal(spreadsheet.redo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(1, 1), 'abc');
});

test('calling preventDefault() after editing the transaction of the change event reverts all changes', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const { version } = spreadsheet;

  spreadsheet.addEventListener('change', event => event.transaction.setValues(1, 1, [['abc']]));
  spreadsheet.addEventListener('change', event => event.preventDefault());
  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
  assert.equal(spreadsheet.version, version);
  assert.equal(spreadsheet.canUndo, false);
});

test('editing the transaction of the change event after preventDefault() throws', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let error;

  spreadsheet.addEventListener('change', event => event.preventDefault());
  spreadsheet.addEventListener('change', event => {
    try {
      event.transaction.setValues(1, 1, [['abc']]);
    } catch (caught) {
      error = caught;
    }
  });
  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.match(error?.message, /aborted/u);
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
});

test('editing the transaction of the change event after it was dispatched throws', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let transaction;

  spreadsheet.addEventListener('change', event => (transaction = event.transaction));
  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.throws(() => transaction.setValues(1, 1, [['abc']]), /dispatched/u);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
});

test('a failed edit on the transaction of the change event is reverted', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let error;

  spreadsheet.addEventListener('change', event => {
    event.transaction.setValues(1, 1, [['abc']]);

    try {
      // The updater fails on the second cell, after the first cell was set.
      event.transaction.setValues(0, 2, 2, 1, (_, x) => {
        if (x === 1) {
          throw new Error('Failed.');
        }

        return 'x';
      });
    } catch (caught) {
      error = caught;
    }
  });

  const undo = spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.equal(error?.message, 'Failed.');
  assert.equal(spreadsheet.getValue(1, 1), 'abc');
  assert.equal(spreadsheet.getValue(0, 2), undefined);

  undo.undo();

  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
});

test('the transaction of the change event of undo or redo cannot be edited', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const errors = [];

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.addEventListener('change', event => {
    try {
      event.transaction.setValues(1, 1, [['abc']]);
    } catch (error) {
      errors.push(error);
    }
  });

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.redo(), true);
  assert.equal(errors.length, 2);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
});
