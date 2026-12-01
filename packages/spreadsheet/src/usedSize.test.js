import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Spreadsheet } from './Spreadsheet.ts';

test('getUsedSize returns 0 x 0 for an empty spreadsheet', () => {
  assert.deepEqual(new Spreadsheet().getUsedSize(), { width: 0, height: 0 });
});

test('getUsedSize covers A1 to the last row and the last column with a value', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => {
    edit.setValues(4, 1, [['a']]);
    edit.setValues(1, 6, [[1]]);
  });

  assert.deepEqual(spreadsheet.getUsedSize(), { width: 5, height: 7 });
});

test('getUsedSize shrinks after the last values are cleared', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit =>
    edit.setValues(0, 0, [
      ['a', '', 'c'],
      ['', '', ''],
      ['', 'b', '']
    ])
  );
  spreadsheet.edit(edit => edit.setValues(2, 0, [['']]));
  spreadsheet.edit(edit => edit.setValues(1, 2, [['']]));

  assert.deepEqual(spreadsheet.getUsedSize(), { width: 1, height: 1 });
});
