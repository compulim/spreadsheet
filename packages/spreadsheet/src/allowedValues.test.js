import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Spreadsheet } from './Spreadsheet.ts';

test('getAllowedValues returns undefined for a free-edit cell', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  assert.equal(spreadsheet.getAllowedValues(0, 0), undefined);
});

test('setAllowedValues trims strings, keeps an empty string and ignores duplicates', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let changes;

  spreadsheet.addEventListener('change', event => (changes = event.changes));
  spreadsheet.edit(edit => edit.setAllowedValues(1, 2, [' apple ', 'banana', '', 'apple', ' ', 1, true]));

  assert.deepEqual(spreadsheet.getAllowedValues(1, 2), ['apple', 'banana', '', 1, true]);
  assert.deepEqual(changes, [
    {
      type: 'allowedValues',
      x: 1,
      y: 2,
      allowedValues: ['apple', 'banana', '', 1, true],
      previousAllowedValues: undefined
    }
  ]);
});

test('setAllowedValues with null or an empty array makes the cell free to edit', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, ['a']));
  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, []));
  assert.equal(spreadsheet.getAllowedValues(0, 0), undefined);

  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, ['a']));
  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, null));
  assert.equal(spreadsheet.getAllowedValues(0, 0), undefined);
});

test('setAllowedValues keeps an allowed value and does not change formatting', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => {
    edit.setValues(0, 0, [['b']]);
    edit.setFormattings(0, 0, [[{ bold: true }]]);
    edit.setAllowedValues(0, 0, ['a', 'b']);
  });

  assert.equal(spreadsheet.getValue(0, 0), 'b');
  assert.equal(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, true);

  // Clearing the cell keeps the allowed values.
  spreadsheet.edit(edit => edit.setValues(0, 0, [['']]));
  assert.deepEqual(spreadsheet.getAllowedValues(0, 0), ['a', 'b']);
});

test('setAllowedValues sets a value not in the list to the first allowed value', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let changes;

  spreadsheet.edit(edit => edit.setValues(0, 0, [['x']]));
  spreadsheet.addEventListener('change', event => (changes = event.changes));
  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, ['a', 'b']));

  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.deepEqual(changes, [
    { type: 'allowedValues', x: 0, y: 0, allowedValues: ['a', 'b'], previousAllowedValues: undefined },
    { type: 'value', x: 0, y: 0, value: 'a', previousValue: 'x' }
  ]);

  // Undo restores both the value and the allowed values.
  assert.equal(spreadsheet.undo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'x');
  assert.equal(spreadsheet.getAllowedValues(0, 0), undefined);

  assert.equal(spreadsheet.redo(), true);
  assert.equal(spreadsheet.getValue(0, 0), 'a');
  assert.deepEqual(spreadsheet.getAllowedValues(0, 0), ['a', 'b']);
});

test('setAllowedValues sets an empty cell to the first allowed value, unless empty is allowed', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => {
    edit.setAllowedValues(0, 0, [1, 2]);
    edit.setAllowedValues(1, 0, ['a', '']);
  });

  assert.equal(spreadsheet.getValue(0, 0), 1);
  assert.equal(spreadsheet.getValue(1, 0), undefined);
});

test('loadJSON keeps values not in the allowed values as-is', () => {
  const json = new Spreadsheet({ columnCount: 5, rowCount: 5 }).toJSON();

  json.cells = [{ x: 0, y: 0, value: 'x' }];
  json.allowedValues = [{ x: 0, y: 0, values: ['a', 'b'] }];

  const spreadsheet = Spreadsheet.fromJSON(json);

  assert.equal(spreadsheet.getValue(0, 0), 'x');
});

test('setAllowedValues without changes does not dispatch change', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });
  let count = 0;

  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, ['a', 'b']));
  spreadsheet.addEventListener('change', () => count++);
  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, ['a', 'b ']));

  assert.equal(count, 0);
});

test('setAllowedValues validates input', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  assert.throws(() => spreadsheet.edit(edit => edit.setAllowedValues(0, 0, 'a')), TypeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setAllowedValues(0, 0, [Infinity])), TypeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setAllowedValues(0, 0, [{}])), TypeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setAllowedValues(5, 0, ['a'])), RangeError);
});

test('setAllowedValues is undoable and rolled back on error', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, ['a']));
  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, ['b', 'c']));

  assert.equal(spreadsheet.undo(), true);
  assert.deepEqual(spreadsheet.getAllowedValues(0, 0), ['a']);
  assert.equal(spreadsheet.redo(), true);
  assert.deepEqual(spreadsheet.getAllowedValues(0, 0), ['b', 'c']);

  assert.throws(() =>
    spreadsheet.edit(edit => {
      edit.setAllowedValues(0, 0, ['d']);

      throw new Error('fail');
    })
  );
  assert.deepEqual(spreadsheet.getAllowedValues(0, 0), ['b', 'c']);
});

test('getAllowedValues returns a copy', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setAllowedValues(0, 0, ['a']));
  spreadsheet.getAllowedValues(0, 0).push('b');

  assert.deepEqual(spreadsheet.getAllowedValues(0, 0), ['a']);
});

test('toJSON saves allowed values and fromJSON restores them', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => {
    edit.setAllowedValues(3, 1, ['x', 2, false]);
    edit.setAllowedValues(0, 0, ['a', 'b']);
  });

  const json = JSON.parse(JSON.stringify(spreadsheet));

  assert.deepEqual(json.allowedValues, [
    { x: 0, y: 0, values: ['a', 'b'] },
    { x: 3, y: 1, values: ['x', 2, false] }
  ]);

  const restored = Spreadsheet.fromJSON(json);

  assert.deepEqual(restored.getAllowedValues(0, 0), ['a', 'b']);
  assert.deepEqual(restored.getAllowedValues(3, 1), ['x', 2, false]);
  assert.deepEqual(restored.toJSON(), spreadsheet.toJSON());
});

test('loadJSON replaces allowed values and accepts JSON without allowed values', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.setAllowedValues(4, 4, ['old']));

  const json = new Spreadsheet({ columnCount: 5, rowCount: 5 }).toJSON();

  delete json.allowedValues;

  spreadsheet.edit(edit => edit.loadJSON(json));

  assert.equal(spreadsheet.getAllowedValues(4, 4), undefined);
  assert.deepEqual(spreadsheet.toJSON().allowedValues, []);
});
