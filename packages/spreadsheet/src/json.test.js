import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Spreadsheet } from './Spreadsheet.ts';

function createSpreadsheet() {
  const spreadsheet = new Spreadsheet({ columnCount: 10, rowCount: 20 });

  spreadsheet.edit(edit => {
    edit.setValues(0, 0, [
      ['a', 1, true],
      ['b', 2.5, false]
    ]);
    edit.setFormattings(0, 0, [[{ bold: true, align: 'center', highlight: { background: '#c6efce', color: '' } }]]);
    edit.setFormattings(1, 1, [[{ format: 'percent' }]]);
    edit.setBorder(0, 0, 2, 2, new Set(['outside']));
    edit.mergeCells(4, 4, 2, 3);
  });
  spreadsheet.setColumnWidth(2, 123);

  return spreadsheet;
}

test('toJSON and fromJSON round trip', () => {
  const spreadsheet = createSpreadsheet();
  const json = JSON.parse(JSON.stringify(spreadsheet));
  const restored = Spreadsheet.fromJSON(json);

  assert.equal(restored.columnCount, 10);
  assert.equal(restored.rowCount, 20);
  assert.equal(restored.getColumnWidth(2), 123);
  assert.deepEqual(restored.getValues(0, 0, 10, 20), spreadsheet.getValues(0, 0, 10, 20));
  assert.deepEqual(restored.getFormattings(0, 0, 10, 20), spreadsheet.getFormattings(0, 0, 10, 20));
  assert.deepEqual(restored.getMerges(), [{ x: 4, y: 4, width: 2, height: 3 }]);

  for (let y = 0; y < 20; y++) {
    for (let x = 0; x < 10; x++) {
      assert.deepEqual(restored.getBorder(x, y), spreadsheet.getBorder(x, y));
    }
  }

  assert.deepEqual(restored.toJSON(), spreadsheet.toJSON());
  assert.equal(restored.canUndo, false);
});

test('loadJSON replaces existing content', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 10, rowCount: 20 });

  spreadsheet.edit(edit => {
    edit.setValues(0, 10, [['x', 'y', 'z']]);
    edit.setBorder(7, 7, 1, 1, new Set(['outside']));
    edit.mergeCells(8, 8, 2);
  });

  let load;

  spreadsheet.addEventListener('change', event => (load = event.load));
  spreadsheet.edit(edit => edit.loadJSON(createSpreadsheet().toJSON()));

  assert.equal(load, true);
  assert.deepEqual(spreadsheet.toJSON(), createSpreadsheet().toJSON());
});

test('loadJSON clears values of hidden cells', () => {
  const json = createSpreadsheet().toJSON();

  json.cells.push(
    { x: 4, y: 4, value: 'top-left' },
    { x: 5, y: 4, value: 'hidden', formatting: { bold: true } },
    { x: 4, y: 6, value: 1 }
  );

  const spreadsheet = Spreadsheet.fromJSON(json);

  assert.deepEqual(spreadsheet.getValues(4, 4, 2, 3), [
    ['top-left', ''],
    ['', ''],
    ['', '']
  ]);
  assert.equal(spreadsheet.getFormattings(5, 4, 1, 1)[0][0].bold, false);
  assert.equal(spreadsheet.toJSON().cells.length, createSpreadsheet().toJSON().cells.length + 1);
});

test('invalid JSON throws and rolls back', () => {
  const spreadsheet = createSpreadsheet();
  const before = spreadsheet.toJSON();

  assert.throws(() => Spreadsheet.fromJSON({ version: 2 }), TypeError);
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadJSON({ ...before, cells: [{ x: 0, y: 0, value: Infinity }] })),
    /Invalid spreadsheet JSON at "cells.0.value"/
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadJSON({ ...before, cells: [{ x: 99, y: 0, value: 'a' }] })),
    RangeError
  );
  assert.deepEqual(spreadsheet.toJSON(), before);
});
