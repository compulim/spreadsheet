import assert from 'node:assert/strict';
import { test } from 'node:test';

import { CHANGE_EVENT_LOOP_LIMIT } from './constants.ts';
import { Spreadsheet } from './Spreadsheet.ts';

test('change event listeners see the spreadsheet before the changes are applied', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['before']]));

  const { version } = spreadsheet;
  const seen = [];

  spreadsheet.addEventListener('change', () => {
    seen.push([spreadsheet.getValues(0, 0, 1, 1), spreadsheet.version, spreadsheet.canRedo]);
  });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['after']]));
  spreadsheet.undo();

  assert.deepEqual(seen, [
    [[['before']], version, false],
    [[['after']], seen[1][1], false]
  ]);
  assert.notEqual(seen[1][1], version);
  assert.deepEqual(spreadsheet.getValues(0, 0, 1, 1), [['before']]);
  assert.equal(spreadsheet.version, version);
});

test('edit() in a change event listener runs after the changes are applied, as a separate undo', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const events = [];

  spreadsheet.addEventListener('change', ({ changes }) => {
    events.push(changes.map(({ x, y, value }) => [x, y, value]));

    if (changes.some(({ x, y }) => x === 0 && y === 0)) {
      spreadsheet.edit(edit => edit.setValues(1, 1, [[`copy of ${spreadsheet.getValues(0, 0, 1, 1)[0][0]}`]]));

      // Queued, not applied yet.
      assert.deepEqual(spreadsheet.getValues(1, 1, 1, 1), [['']]);
    }
  });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['abc']]));

  // The listener ran before the changes were applied, the queued edit runs after.
  assert.deepEqual(spreadsheet.getValues(0, 0, 2, 2), [
    ['abc', ''],
    ['', 'copy of abc']
  ]);
  assert.deepEqual(events, [[[0, 0, 'abc']], [[1, 1, 'copy of abc']]]);

  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getValues(0, 0, 2, 2), [
    ['abc', ''],
    ['', '']
  ]);
});

test('edit() in a change event listener with mergePreviousUndo is undone with the transaction', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.addEventListener(
    'change',
    () => spreadsheet.edit(edit => edit.setValues(1, 0, [['b']]), { mergePreviousUndo: true }),
    { once: true }
  );

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [['a', 'b']]);

  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [['', '']]);
  assert.equal(spreadsheet.canUndo, false);

  assert.equal(spreadsheet.redo(), true);
  assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [['a', 'b']]);
});

test('edit() in a change event listener still runs if the event is canceled', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  // Validation: replaces invalid values with sanitized ones.
  spreadsheet.addEventListener('change', event => {
    for (const change of event.changes) {
      if (change.type === 'value' && typeof change.value === 'string' && change.value !== change.value.trim()) {
        event.preventDefault();
        spreadsheet.edit(edit => edit.setValues(change.x, change.y, [[change.value.trim()]]));
      }
    }
  });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['  abc  ']]));

  assert.deepEqual(spreadsheet.getValues(0, 0, 1, 1), [['abc']]);

  // Only the sanitized edit is in the undo history.
  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getValues(0, 0, 1, 1), [['']]);
  assert.equal(spreadsheet.canUndo, false);
});

test('edit() in a change event listener of an undo runs after the undo', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  const handleChange = () => spreadsheet.edit(edit => edit.setValues(1, 0, [['undone']]));

  spreadsheet.addEventListener('change', handleChange, { once: true });

  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [['', 'undone']]);

  // The queued edit cleared the redo stack.
  assert.equal(spreadsheet.canRedo, false);
});

test(`edit() in change event listeners throws after ${CHANGE_EVENT_LOOP_LIMIT} events in a row`, () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let count = 0;
  let error;

  spreadsheet.addEventListener('change', () => {
    try {
      spreadsheet.edit(edit => edit.setValues(0, 0, [[++count]]));
    } catch (thrown) {
      error = thrown;
    }
  });

  spreadsheet.edit(edit => edit.setValues(0, 0, [[0]]));

  assert.match(error?.message, /likely an infinite loop/u);
  assert.equal(count, CHANGE_EVENT_LOOP_LIMIT);
  assert.deepEqual(spreadsheet.getValues(0, 0, 1, 1), [[CHANGE_EVENT_LOOP_LIMIT]]);

  // A new edit() starts counting again.
  error = undefined;
  count = 0;
  spreadsheet.edit(edit => edit.setValues(0, 0, [['again']]));

  assert.ok(error);
  assert.equal(count, CHANGE_EVENT_LOOP_LIMIT);
});

test('undo() and redo() return false instead of throwing inside edit() or a change event listener', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const results = [];

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.edit(edit => {
    results.push(spreadsheet.undo(), spreadsheet.redo());
    edit.setValues(0, 0, [['b']]);
  });

  const handleChange = () => results.push(spreadsheet.undo(), spreadsheet.redo());

  spreadsheet.addEventListener('change', handleChange);
  spreadsheet.edit(edit => edit.setValues(0, 0, [['c']]));
  spreadsheet.removeEventListener('change', handleChange);

  assert.deepEqual(results, [false, false, false, false]);
  assert.deepEqual(spreadsheet.getValues(0, 0, 1, 1), [['c']]);

  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getValues(0, 0, 1, 1), [['b']]);
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getValues(0, 0, 1, 1), [['']]);
  assert.equal(spreadsheet.undo(), false);
});

test('edit() in a selectionchange listener during undo is queued after the undo history is updated', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.edit(edit => edit.setValues(2, 2, [['b']]));
  spreadsheet.addEventListener('selectionchange', () => spreadsheet.edit(edit => edit.setValues(4, 4, [['c']])), {
    once: true
  });

  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getValues(4, 4, 1, 1), [['c']]);
  assert.deepEqual(spreadsheet.getValues(2, 2, 1, 1), [['']]);

  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getValues(4, 4, 1, 1), [['']]);
  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getValues(0, 0, 1, 1), [['']]);
  assert.equal(spreadsheet.canUndo, false);
});
