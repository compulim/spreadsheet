import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Spreadsheet } from './Spreadsheet.ts';

function createSpreadsheet() {
  const spreadsheet = new Spreadsheet({ columnCount: 10, rowCount: 20 });

  spreadsheet.edit(edit => {
    edit.setValues(0, 0, [
      ['a', 1, true],
      ['b', 2.5, 'x,"y"']
    ]);
    edit.setFormattings(0, 0, [[{ bold: true, italic: true }]]);
    edit.setFormattings(1, 1, [[{ align: 'center', highlight: { background: '#c6efce', color: '' } }]]);
    edit.setBorder(0, 0, 1, 1, new Set(['top', 'left']));
    edit.setBorder(2, 1, 1, 1, new Set(['right', 'bottom']));
    edit.setAllowedValues(2, 0, [true, false]);
    edit.setAllowedValues(0, 3, ['', 'abc', 123, true]);
  });

  return spreadsheet;
}

test('toCSV() without options returns values only', () => {
  const spreadsheet = createSpreadsheet();

  assert.equal(spreadsheet.toCSV(), 'a,1,TRUE\r\nb,2.5,"x,""y"""\r\n');
  assert.equal(spreadsheet.toCSV({ multiple: false }), spreadsheet.toCSV());
});

test('toCSV({ multiple: true }) returns multiple CSV files', () => {
  const files = createSpreadsheet().toCSV({ multiple: true });

  assert.deepEqual(Object.keys(files), ['values', 'formattings', 'borders', 'allowedValues']);
  // All files have the same dimension (4 columns x 4 rows), covering every value, formatting, border and allowed values.
  assert.equal(files.values, 'a,1,TRUE,\r\nb,2.5,"x,""y""",\r\n,,,\r\n,,,\r\n');
  assert.equal(
    files.formattings,
    '"{""bold"":true,""italic"":true}",,,\r\n,"{""align"":""center"",""highlight"":{""background"":""#c6efce"",""color"":""""}}",,\r\n,,,\r\n,,,\r\n'
  );
  // Only top and left borders are saved: right and bottom of C2 are the left of D2 and the top of C3.
  assert.equal(files.borders, 'top left,,,\r\n,,,left\r\n,,top,\r\n,,,\r\n');
  assert.equal(files.allowedValues, ',,"[true,false]",\r\n,,,\r\n,,,\r\n"["""",""abc"",123,true]",,,\r\n');
});

test('toCSV({ multiple: true }) of an empty spreadsheet', () => {
  assert.deepEqual(new Spreadsheet().toCSV({ multiple: true }), {
    values: '',
    formattings: '',
    borders: '',
    allowedValues: ''
  });
});

test('fromCSV() round trip with multiple CSV files', () => {
  const spreadsheet = createSpreadsheet();
  const restored = Spreadsheet.fromCSV(spreadsheet.toCSV({ multiple: true }));

  assert.deepEqual(restored.getValues(0, 0, 10, 20), spreadsheet.getValues(0, 0, 10, 20));
  assert.deepEqual(restored.getFormattings(0, 0, 10, 20), spreadsheet.getFormattings(0, 0, 10, 20));

  for (let y = 0; y < 20; y++) {
    for (let x = 0; x < 10; x++) {
      assert.deepEqual(restored.getBorder(x, y), spreadsheet.getBorder(x, y), `border of (${x}, ${y})`);
      assert.deepEqual(restored.getAllowedValues(x, y), spreadsheet.getAllowedValues(x, y));
    }
  }

  assert.deepEqual(restored.toCSV({ multiple: true }), spreadsheet.toCSV({ multiple: true }));
});

test('loadCSV() with some of the files', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 3, rowCount: 3 });
  let load;

  spreadsheet.addEventListener('change', event => (load = event.load));
  spreadsheet.edit(edit =>
    edit.loadCSV({
      values: 'a,b\r\n',
      formattings: '{"bold":true},,{"italic":true}\r\n{"bold":true}\r\n',
      borders: ' left  top ,left,\r\n,,,top\r\n,,,\r\n,,,\r\nleft\r\n'
    })
  );

  assert.equal(load, true);
  assert.deepEqual(spreadsheet.getValues(0, 0, 3, 1), [['a', 'b', '']]);
  assert.equal(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, true);
  // Empty cells cannot be formatted.
  assert.equal(spreadsheet.getFormattings(2, 0, 1, 1)[0][0].italic, false);
  assert.equal(spreadsheet.getFormattings(0, 1, 1, 1)[0][0].bold, false);
  assert.deepEqual(spreadsheet.getBorder(0, 0), { top: true, right: true, bottom: false, left: true });
  // Cells outside of the spreadsheet are ignored.
  assert.deepEqual(spreadsheet.getBorder(2, 0), { top: false, right: false, bottom: false, left: false });
  assert.deepEqual(spreadsheet.getBorder(2, 2), { top: false, right: false, bottom: false, left: false });
  assert.equal(spreadsheet.getAllowedValues(0, 0), undefined);
});

test('loadCSV() keeps values not in allowed values', () => {
  const spreadsheet = Spreadsheet.fromCSV({ values: 'x\r\n', allowedValues: '"["""",""abc"",123,true]"\r\n' });

  assert.equal(spreadsheet.getValue(0, 0), 'x');
  assert.deepEqual(spreadsheet.getAllowedValues(0, 0), ['', 'abc', 123, true]);
});

test('loadCSV() with invalid files', () => {
  const spreadsheet = new Spreadsheet();

  assert.throws(() => spreadsheet.edit(edit => edit.loadCSV(null)), TypeError);
  assert.throws(() => spreadsheet.edit(edit => edit.loadCSV({ values: 1 })), /CSV file "values" must be a string/u);
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a,b', formattings: ',{bold}' })),
    /^TypeError: Invalid formatting at B1: /u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a,b', formattings: '"{""bold"":1}"' })),
    /^TypeError: Invalid formatting at A1: Invalid formatting at "bold"/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ borders: '\r\ntop middle' })),
    /^TypeError: Invalid border at A2: Border must be "top" or "left", got "middle"/u
  );
  // Right and bottom borders are derived from the neighboring cells, and are not accepted.
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ borders: ',right' })),
    /^TypeError: Invalid border at B1: Border must be "top" or "left", got "right"/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ borders: 'bottom' })),
    /^TypeError: Invalid border at A1: Border must be "top" or "left", got "bottom"/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ allowedValues: '"{}"' })),
    /^TypeError: Invalid allowed values at A1: Allowed values must be an array/u
  );

  // Failed loads are rolled back.
  assert.equal(spreadsheet.getValue(0, 0), undefined);
});
