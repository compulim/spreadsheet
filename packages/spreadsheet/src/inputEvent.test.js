import assert from 'node:assert/strict';
import { test } from 'node:test';

import { Spreadsheet } from './Spreadsheet.ts';
import { SpreadsheetInputEvent } from './SpreadsheetInputEvent.ts';

test('beforeinput is cancelable and dispatched before applying, input is not cancelable and dispatched after', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const events = [];

  for (const type of ['beforeinput', 'input', 'change']) {
    spreadsheet.addEventListener(type, event =>
      events.push({
        type: event.type,
        cancelable: event.cancelable,
        inputType: event.inputType,
        isInputEvent: event instanceof SpreadsheetInputEvent,
        value: spreadsheet.getValue(0, 0),
        changes: event.changes.length
      })
    );
  }

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.deepEqual(events, [
    { type: 'beforeinput', cancelable: true, inputType: 'edit', isInputEvent: true, value: undefined, changes: 1 },
    { type: 'input', cancelable: false, inputType: 'edit', isInputEvent: true, value: 'a', changes: 1 }
  ]);
});

test('canceling beforeinput applies nothing', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const { version } = spreadsheet;
  let inputCount = 0;

  spreadsheet.addEventListener('beforeinput', event => {
    event.preventDefault();
  });
  spreadsheet.addEventListener('input', () => inputCount++);
  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.version, version);
  assert.equal(spreadsheet.canUndo, false);
  assert.equal(inputCount, 0);
});

test('edit() after preventDefault() throws', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let error;

  spreadsheet.addEventListener('beforeinput', event => event.preventDefault());
  spreadsheet.addEventListener('beforeinput', () => {
    try {
      spreadsheet.edit(edit => edit.setValues(1, 1, [['joined']]));
    } catch (err) {
      error = err;
    }
  });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.match(error?.message, /canceled/);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
});

test('edit() in beforeinput joins the transaction', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const seen = [];
  const inputEvents = [];
  let historyChangeCount = 0;

  spreadsheet.addEventListener('beforeinput', event => {
    if (event.inputType !== 'edit') {
      return;
    }

    seen.push(['first', event.changes.length]);

    spreadsheet.edit(edit => {
      // The callback sees the pending changes.
      seen.push(['callback', spreadsheet.getValue(0, 0)]);
      edit.setValues(1, 1, [[`${spreadsheet.getValue(0, 0)}!`]]);
    });

    // Outside the callback, the spreadsheet is still as it was.
    seen.push(['after', spreadsheet.getValue(0, 0), spreadsheet.getValue(1, 1), event.changes.length]);
  });
  spreadsheet.addEventListener(
    'beforeinput',
    event => event.inputType === 'edit' && seen.push(['second', event.changes.length])
  );
  spreadsheet.addEventListener(
    'input',
    event => event.inputType === 'edit' && inputEvents.push(event.changes.map(({ value }) => value))
  );
  spreadsheet.addEventListener('historychange', () => historyChangeCount++);

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.deepEqual(seen, [
    ['first', 1],
    ['callback', 'a'],
    ['after', undefined, undefined, 2],
    ['second', 2]
  ]);
  assert.deepEqual(inputEvents, [['a', 'a!']]);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(1, 1), 'a!');

  // A single undo step.
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
  assert.equal(spreadsheet.canUndo, false);

  assert.equal(spreadsheet.redo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(1, 1), 'a!');
});

test('edit() throwing in beforeinput is rolled back and keeps the pending transaction', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let error;

  spreadsheet.addEventListener('beforeinput', () => {
    try {
      spreadsheet.edit(edit => {
        edit.setValues(1, 1, [['x']]);

        throw new Error('artificial');
      });
    } catch (err) {
      error = err;
    }

    assert.equal(spreadsheet.getValue(0, 0), undefined);
    assert.equal(spreadsheet.getValue(1, 1), undefined);
  });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.equal(error?.message, 'artificial');
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(1, 1), undefined);
});

test('edit() in beforeinput loading CSV clears the history', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let load;

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  const handleBeforeInput = () => spreadsheet.edit(edit => edit.loadCSV('x,y'));

  spreadsheet.addEventListener('beforeinput', handleBeforeInput);
  spreadsheet.addEventListener('input', event => (load = event.load));
  spreadsheet.edit(edit => edit.setValues(2, 2, [['b']]));

  assert.equal(load, true);
  assert.equal(spreadsheet.getValue(0, 0), 'x');
  assert.equal(spreadsheet.canUndo, false);
});

test('edit() in input is a separate transaction', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const events = [];

  spreadsheet.addEventListener('beforeinput', event => events.push(`beforeinput ${event.changes[0].value}`));
  spreadsheet.addEventListener('input', event => {
    events.push(`input ${event.changes[0].value}`);

    event.inputType === 'edit' &&
      event.changes[0].value === 'a' &&
      spreadsheet.edit(edit => edit.setValues(1, 1, [['b']]));
  });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  assert.deepEqual(events, ['beforeinput a', 'input a', 'beforeinput b', 'input b']);

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(1, 1), undefined);

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.canUndo, false);
});

test('undo and redo dispatch beforeinput and input', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const events = [];

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a', 'b']]));

  for (const type of ['beforeinput', 'input']) {
    spreadsheet.addEventListener(type, event =>
      events.push([
        event.type,
        event.inputType,
        event.cancelable,
        spreadsheet.getValue(0, 0),
        event.changes.map(({ x }) => x)
      ])
    );
  }

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.redo(), true);

  assert.deepEqual(events, [
    ['beforeinput', 'historyUndo', true, 'a', [1, 0]],
    ['input', 'historyUndo', false, undefined, [1, 0]],
    ['beforeinput', 'historyRedo', true, undefined, [0, 1]],
    ['input', 'historyRedo', false, 'a', [0, 1]]
  ]);
});

test('edit() in beforeinput of undo throws', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let error;

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.addEventListener('beforeinput', () => {
    try {
      spreadsheet.edit(edit => edit.setValues(1, 1, [['b']]));
    } catch (err) {
      error = err;
    }
  });

  assert.equal(spreadsheet.undo(), true);
  assert.match(error?.message, /undo or redo/);
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.getValue(1, 1), undefined);
  assert.equal(spreadsheet.canRedo, true);
});

test('undo() returns false in beforeinput and works in input', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const results = [];

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));

  const handleBeforeInput = event =>
    event.inputType === 'edit' && results.push(['beforeinput', spreadsheet.undo(), spreadsheet.redo()]);
  const handleInput = event => event.inputType === 'edit' && results.push(['input', spreadsheet.undo()]);

  spreadsheet.addEventListener('beforeinput', handleBeforeInput);
  spreadsheet.addEventListener('input', handleInput);
  spreadsheet.edit(edit => edit.setValues(1, 1, [['b']]));

  spreadsheet.removeEventListener('beforeinput', handleBeforeInput);
  spreadsheet.removeEventListener('input', handleInput);

  assert.deepEqual(results, [
    ['beforeinput', false, false],
    ['input', true]
  ]);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(1, 1), undefined);
  assert.equal(spreadsheet.canRedo, true);
});

test('undo() and edit() in the callback do not dispatch events in the middle', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const events = [];

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.addEventListener('input', () => events.push('input'));
  spreadsheet.edit(edit => {
    assert.equal(spreadsheet.undo(), false);
    edit.setValues(1, 1, [['b']]);
    spreadsheet.edit(inner => inner.setValues(2, 2, [['c']]));
  });

  assert.deepEqual(events, ['input']);
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.equal(spreadsheet.getValue(2, 2), undefined);
});

test('selection and undo history are consistent when input is dispatched', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  const states = [];

  spreadsheet.edit(edit => edit.setValues(1, 2, [['a']]));
  spreadsheet.addEventListener('input', ({ inputType }) =>
    states.push([
      inputType,
      spreadsheet.canUndo,
      spreadsheet.canRedo,
      spreadsheet.selection.activeCell.column,
      spreadsheet.selection.activeCell.row
    ])
  );

  // Edit in selectionchange during undo is a separate transaction, after the history is updated.
  const handleSelectionChange = () => spreadsheet.edit(edit => edit.setValues(4, 4, [['x']]));

  spreadsheet.addEventListener('selectionchange', handleSelectionChange, { once: true });

  assert.equal(spreadsheet.undo(), true);

  assert.deepEqual(states, [
    ['edit', true, false, 1, 2],
    ['historyUndo', true, false, 1, 2]
  ]);
  assert.equal(spreadsheet.getValue(1, 2), undefined);
  assert.equal(spreadsheet.getValue(4, 4), 'x');

  // Undo the edit made in selectionchange, then nothing else.
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(4, 4), undefined);
  assert.equal(spreadsheet.canUndo, false);
});

test('change event is not dispatched', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let count = 0;

  spreadsheet.addEventListener('change', () => count++);
  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.undo();

  assert.equal(count, 0);
});

test('undo and redo of a full-sheet edit do not fail', () => {
  const spreadsheet = new Spreadsheet();
  const { columnCount, rowCount } = spreadsheet;
  const inputTypes = [];

  spreadsheet.edit(edit => edit.setValues(0, 0, columnCount, rowCount, () => 'x'));
  spreadsheet.addEventListener('input', ({ inputType }) => inputTypes.push(inputType));

  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(columnCount - 1, rowCount - 1), undefined);
  assert.deepEqual(JSON.parse(JSON.stringify(spreadsheet.selection.range)), {
    left: 0,
    top: 0,
    right: columnCount - 1,
    bottom: rowCount - 1
  });

  assert.equal(spreadsheet.redo(), true);
  assert.equal(spreadsheet.getValue(columnCount - 1, rowCount - 1), 'x');
  assert.deepEqual(inputTypes, ['historyUndo', 'historyRedo']);
});

test('edit() in beforeinput can join a full-sheet edit', () => {
  const spreadsheet = new Spreadsheet();
  const { columnCount, rowCount } = spreadsheet;

  spreadsheet.addEventListener(
    'beforeinput',
    event =>
      event.inputType === 'edit' &&
      event.changes.length === 1 &&
      spreadsheet.edit(edit => edit.setValues(0, 0, columnCount, rowCount, () => 'y'))
  );
  spreadsheet.edit(edit => edit.setValues(0, 0, [['x']]));

  assert.equal(spreadsheet.getValue(columnCount - 1, rowCount - 1), 'y');
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(columnCount - 1, rowCount - 1), undefined);
  assert.equal(spreadsheet.canUndo, false);
});
