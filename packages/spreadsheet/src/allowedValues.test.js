import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Worksheet } from './Worksheet.ts';

test('getAllowedValues returns undefined for a free-edit cell', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  assert.equal(worksheet.getAllowedValues(0, 0), undefined);
});

test('setAllowedValues trims strings, keeps an empty string and ignores duplicates', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });
  let changes;

  worksheet.addEventListener('change', event => (changes = event.changes));
  worksheet.edit(edit => edit.setAllowedValues(1, 2, [' apple ', 'banana', '', 'apple', ' ', 1, true]));

  assert.deepEqual(worksheet.getAllowedValues(1, 2), ['apple', 'banana', '', 1, true]);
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
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  worksheet.edit(edit => edit.setAllowedValues(0, 0, ['a']));
  worksheet.edit(edit => edit.setAllowedValues(0, 0, []));
  assert.equal(worksheet.getAllowedValues(0, 0), undefined);

  worksheet.edit(edit => edit.setAllowedValues(0, 0, ['a']));
  worksheet.edit(edit => edit.setAllowedValues(0, 0, null));
  assert.equal(worksheet.getAllowedValues(0, 0), undefined);
});

test('setAllowedValues keeps an allowed value and does not change formatting', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  worksheet.edit(edit => {
    edit.setValue(0, 0, 'b');
    edit.setFormattings([[{ bold: true }]]);
    edit.setAllowedValues(0, 0, ['a', 'b']);
  });

  assert.equal(worksheet.getValue(0, 0), 'b');
  assert.equal(worksheet.getFormattings(0, 0, 1, 1)[0][0].bold, true);

  // Clearing the cell keeps the allowed values.
  worksheet.edit(edit => edit.setValue(0, 0, ''));
  assert.deepEqual(worksheet.getAllowedValues(0, 0), ['a', 'b']);
});

test('setAllowedValues sets a value not in the list to the first allowed value', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });
  let changes;

  worksheet.edit(edit => edit.setValue(0, 0, 'x'));
  worksheet.addEventListener('change', event => (changes = event.changes));
  worksheet.edit(edit => edit.setAllowedValues(0, 0, ['a', 'b']));

  assert.equal(worksheet.getValue(0, 0), 'a');
  assert.deepEqual(changes, [
    { type: 'allowedValues', x: 0, y: 0, allowedValues: ['a', 'b'], previousAllowedValues: undefined },
    { type: 'value', x: 0, y: 0, value: 'a', previousValue: 'x' }
  ]);

  // Undo restores both the value and the allowed values.
  assert.equal(worksheet.undo(), true);
  assert.equal(worksheet.getValue(0, 0), 'x');
  assert.equal(worksheet.getAllowedValues(0, 0), undefined);

  assert.equal(worksheet.redo(), true);
  assert.equal(worksheet.getValue(0, 0), 'a');
  assert.deepEqual(worksheet.getAllowedValues(0, 0), ['a', 'b']);
});

test('setAllowedValues sets an empty cell to the first allowed value, unless empty is allowed', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  worksheet.edit(edit => {
    edit.setAllowedValues(0, 0, [1, 2]);
    edit.setAllowedValues(1, 0, ['a', '']);
  });

  assert.equal(worksheet.getValue(0, 0), 1);
  assert.equal(worksheet.getValue(1, 0), undefined);
});

test('loadJSON keeps values not in the allowed values as-is', () => {
  const json = new Worksheet({ columnCount: 5, rowCount: 5 }).toJSON();

  json.cells = [{ x: 0, y: 0, value: 'x' }];
  json.allowedValues = [{ x: 0, y: 0, values: ['a', 'b'] }];

  const worksheet = Worksheet.fromJSON(json);

  assert.equal(worksheet.getValue(0, 0), 'x');
});

test('setAllowedValues without changes does not dispatch change', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });
  let count = 0;

  worksheet.edit(edit => edit.setAllowedValues(0, 0, ['a', 'b']));
  worksheet.addEventListener('change', () => count++);
  worksheet.edit(edit => edit.setAllowedValues(0, 0, ['a', 'b ']));

  assert.equal(count, 0);
});

test('setAllowedValues validates input', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  assert.throws(() => worksheet.edit(edit => edit.setAllowedValues(0, 0, 'a')), TypeError);
  assert.throws(() => worksheet.edit(edit => edit.setAllowedValues(0, 0, [Infinity])), TypeError);
  assert.throws(() => worksheet.edit(edit => edit.setAllowedValues(0, 0, [{}])), TypeError);
  assert.throws(() => worksheet.edit(edit => edit.setAllowedValues(5, 0, ['a'])), RangeError);
});

test('setAllowedValues is undoable and rolled back on error', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  worksheet.edit(edit => edit.setAllowedValues(0, 0, ['a']));
  worksheet.edit(edit => edit.setAllowedValues(0, 0, ['b', 'c']));

  assert.equal(worksheet.undo(), true);
  assert.deepEqual(worksheet.getAllowedValues(0, 0), ['a']);
  assert.equal(worksheet.redo(), true);
  assert.deepEqual(worksheet.getAllowedValues(0, 0), ['b', 'c']);

  assert.throws(() =>
    worksheet.edit(edit => {
      edit.setAllowedValues(0, 0, ['d']);

      throw new Error('fail');
    })
  );
  assert.deepEqual(worksheet.getAllowedValues(0, 0), ['b', 'c']);
});

test('getAllowedValues returns a copy', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  worksheet.edit(edit => edit.setAllowedValues(0, 0, ['a']));
  worksheet.getAllowedValues(0, 0).push('b');

  assert.deepEqual(worksheet.getAllowedValues(0, 0), ['a']);
});

test('toJSON saves allowed values and fromJSON restores them', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  worksheet.edit(edit => {
    edit.setAllowedValues(3, 1, ['x', 2, false]);
    edit.setAllowedValues(0, 0, ['a', 'b']);
  });

  const json = JSON.parse(JSON.stringify(worksheet));

  assert.deepEqual(json.allowedValues, [
    { x: 0, y: 0, values: ['a', 'b'] },
    { x: 3, y: 1, values: ['x', 2, false] }
  ]);

  const restored = Worksheet.fromJSON(json);

  assert.deepEqual(restored.getAllowedValues(0, 0), ['a', 'b']);
  assert.deepEqual(restored.getAllowedValues(3, 1), ['x', 2, false]);
  assert.deepEqual(restored.toJSON(), worksheet.toJSON());
});

test('loadJSON replaces allowed values and accepts JSON without allowed values', () => {
  const worksheet = new Worksheet({ columnCount: 5, rowCount: 5 });

  worksheet.edit(edit => edit.setAllowedValues(4, 4, ['old']));

  const json = new Worksheet({ columnCount: 5, rowCount: 5 }).toJSON();

  delete json.allowedValues;

  worksheet.edit(edit => edit.loadJSON(json));

  assert.equal(worksheet.getAllowedValues(4, 4), undefined);
  assert.deepEqual(worksheet.toJSON().allowedValues, []);
});
