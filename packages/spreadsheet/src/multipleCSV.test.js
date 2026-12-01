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
    edit.mergeCells(3, 2, 2, 3);
  });

  spreadsheet.setColumnWidth(1, 120.5);
  spreadsheet.setColumnWidth(4, 0);

  return spreadsheet;
}

test('toCSV() without options returns values only', () => {
  const spreadsheet = createSpreadsheet();

  assert.equal(spreadsheet.toCSV(), 'a,1,TRUE\r\nb,2.5,"x,""y"""\r\n');
  assert.equal(spreadsheet.toCSV({ multiple: false }), spreadsheet.toCSV());
});

test('toCSV({ multiple: true }) returns multiple CSV files', () => {
  const files = createSpreadsheet().toCSV({ multiple: true });

  assert.deepEqual(Object.keys(files), ['values', 'formattings', 'borders', 'merges', 'allowedValues', 'columnWidths']);
  // All files have the same number of columns (5 columns) and rows (5 rows, the maximum of all files), covering every
  // value, formatting, border, merged cell, allowed values and column width.
  assert.equal(files.values, 'a,1,TRUE,,\r\nb,2.5,"x,""y""",,\r\n,,,,\r\n,,,,\r\n,,,,\r\n');
  assert.equal(
    files.formattings,
    '"{""bold"":true,""italic"":true}",,,,\r\n,"{""align"":""center"",""highlight"":{""background"":""#c6efce"",""color"":""""}}",,,\r\n,,,,\r\n,,,,\r\n,,,,\r\n'
  );
  // Only top and left borders are saved: right and bottom of C2 are the left of D2 and the top of C3.
  assert.equal(files.borders, 'top left,,,,\r\n,,,left,\r\n,,top,,\r\n,,,,\r\n,,,,\r\n');
  // The merged cell D3:E5 is "2x3" at the top-left cell and "-" at other cells.
  assert.equal(files.merges, ',,,,\r\n,,,,\r\n,,,2x3,-\r\n,,,-,-\r\n,,,-,-\r\n');
  assert.equal(files.allowedValues, ',,"[true,false]",,\r\n,,,,\r\n,,,,\r\n"["""",""abc"",123,true]",,,,\r\n,,,,\r\n');
  // Column widths is a single row.
  assert.equal(files.columnWidths, '100,120.5,100,100,0\r\n');
});

test('toCSV({ multiple: true }) with column widths wider than the content', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.setColumnWidth(2, 50);

  assert.deepEqual(spreadsheet.toCSV({ multiple: true }), {
    values: 'a,,\r\n',
    formattings: ',,\r\n',
    borders: ',,\r\n',
    merges: ',,\r\n',
    allowedValues: ',,\r\n',
    columnWidths: '100,100,50\r\n'
  });
});

test('toCSV({ multiple: true }) with column widths only', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.setColumnWidth(1, 50);

  const files = spreadsheet.toCSV({ multiple: true });

  assert.deepEqual(files, {
    values: ',\r\n',
    formattings: ',\r\n',
    borders: ',\r\n',
    merges: ',\r\n',
    allowedValues: ',\r\n',
    columnWidths: '100,50\r\n'
  });

  const restored = Spreadsheet.fromCSV(files);

  assert.equal(restored.getColumnWidth(0), 100);
  assert.equal(restored.getColumnWidth(1), 50);
  assert.deepEqual(restored.toCSV({ multiple: true }), files);
});

test('toCSV({ multiple: true }) with content wider than column widths', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.setValues(2, 0, [['a']]));
  spreadsheet.setColumnWidth(0, 50);

  assert.equal(spreadsheet.toCSV({ multiple: true }).columnWidths, '50,100,100\r\n');
});

test('toCSV({ multiple: true }) of an empty spreadsheet', () => {
  assert.deepEqual(new Spreadsheet().toCSV({ multiple: true }), {
    values: '',
    formattings: '',
    borders: '',
    merges: '',
    allowedValues: '',
    columnWidths: ''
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

  assert.deepEqual(restored.getMerges(), [{ x: 3, y: 2, width: 2, height: 3 }]);

  for (let x = 0; x < 10; x++) {
    assert.equal(restored.getColumnWidth(x), spreadsheet.getColumnWidth(x), `width of column ${x}`);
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
  assert.equal(spreadsheet.getColumnWidth(0), 100);
});

test('loadCSV() with column widths', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 3, rowCount: 3 });

  // Column widths outside of the spreadsheet are ignored.
  spreadsheet.edit(edit => edit.loadCSV({ values: '', columnWidths: ' 50 ,0,1.5,200\r\n' }));

  assert.equal(spreadsheet.getColumnWidth(0), 50);
  assert.equal(spreadsheet.getColumnWidth(1), 0);
  assert.equal(spreadsheet.getColumnWidth(2), 1.5);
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
  // Values CSV is required.
  assert.throws(() => spreadsheet.edit(edit => edit.loadCSV({})), /CSV file "values" must be a string/u);
  assert.throws(() => Spreadsheet.fromCSV({ borders: 'top' }), /CSV file "values" must be a string/u);
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', columnWidths: 1 })),
    /CSV file "columnWidths" must be a string/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a', columnWidths: '100\r\n100' })),
    /^TypeError: Invalid column widths: Column widths must be a single row/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a', columnWidths: '100,abc' })),
    /^TypeError: Invalid column width at B1: Column width must be a non-negative finite number, got "abc"/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a', columnWidths: '100,,100' })),
    /^TypeError: Invalid column width at B1: /u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a', columnWidths: '0x10' })),
    /^TypeError: Invalid column width at A1: /u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a', columnWidths: '-1' })),
    /^TypeError: Invalid column width at A1: /u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a', columnWidths: 'Infinity' })),
    /^TypeError: Invalid column width at A1: /u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a,b', formattings: ',{bold}' })),
    /^TypeError: Invalid formatting at B1: /u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: 'a,b', formattings: '"{""bold"":1}"' })),
    /^TypeError: Invalid formatting at A1: Invalid formatting at "bold"/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', borders: '\r\ntop middle' })),
    /^TypeError: Invalid border at A2: Border must be "top" or "left", got "middle"/u
  );
  // Right and bottom borders are derived from the neighboring cells, and are not accepted.
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', borders: ',right' })),
    /^TypeError: Invalid border at B1: Border must be "top" or "left", got "right"/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', borders: 'bottom' })),
    /^TypeError: Invalid border at A1: Border must be "top" or "left", got "bottom"/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', allowedValues: '"{}"' })),
    /^TypeError: Invalid allowed values at A1: Allowed values must be an array/u
  );

  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', merges: '2x' })),
    /^TypeError: Invalid merged cell at A1: Merged cell must be "<width>x<height>"/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', merges: '0x1' })),
    /^TypeError: Invalid merged cell at A1: Merged cell must be "<width>x<height>"/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', merges: ',merged' })),
    /^TypeError: Invalid merged cell at B1: Merged cell must be "<width>x<height>"/u
  );
  // Cells of a merged cell other than the top-left cell must be "-".
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', merges: '2x2,-\r\n-,' })),
    /^TypeError: Invalid merged cell at B2: Cell must be "-" as it is part of the merged cell at A1/u
  );
  // "-" must be part of a merged cell.
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', merges: '1x2,-\r\n-,' })),
    /^TypeError: Invalid merged cell at B1: "-" must be part of a merged cell/u
  );
  // Merged cells must not overlap.
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', merges: '2x2,-\r\n-,1x2\r\n,-' })),
    /^TypeError: Invalid merged cell at B2: Merged cells must not overlap, B2 is also part of the merged cell at A1/u
  );
  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', merges: ',1x2\r\n2x1,-' })),
    /^TypeError: Invalid merged cell at A2: Merged cells must not overlap, B2 is also part of the merged cell at B1/u
  );
  assert.throws(
    () => new Spreadsheet({ columnCount: 3, rowCount: 3 }).edit(edit => edit.loadCSV({ values: '', merges: ',,2x1' })),
    /^TypeError: Invalid merged cell at C1: Merged cell "2x1" must be inside of the spreadsheet/u
  );

  // Failed loads are rolled back.
  assert.equal(spreadsheet.getValue(0, 0), undefined);
  assert.equal(spreadsheet.getColumnWidth(0), 100);
});

test('loadCSV() with merged cells', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit =>
    edit.loadCSV({ values: 'a,,b\r\n', merges: ' 2x2 , - ,1x1\r\n-,-\r\n,,3x1,-,-\r\n,,,,,1x1\r\n' })
  );

  // Merged cells outside of the spreadsheet are ignored.
  assert.deepEqual(
    spreadsheet.getMerges().sort((a, b) => a.y - b.y || a.x - b.x),
    [
      { x: 0, y: 0, width: 2, height: 2 },
      { x: 2, y: 0, width: 1, height: 1 },
      { x: 2, y: 2, width: 3, height: 1 }
    ]
  );
  assert.deepEqual(spreadsheet.getValues(0, 0, 3, 1), [['a', '', 'b']]);
});

test('loadCSV() clears values of hidden cells', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.mergeCells(3, 3, 2, 2));
  spreadsheet.edit(edit =>
    edit.loadCSV({
      values: 'a,b,c\r\nd,e,f\r\n,,,,\r\n,,,x,y\r\n,,,z\r\n',
      formattings: ',"{""bold"":true}"\r\n',
      merges: '2x2,-\r\n-,-\r\n'
    })
  );

  assert.deepEqual(spreadsheet.getValues(0, 0, 5, 5), [
    ['a', '', 'c', '', ''],
    ['', '', 'f', '', ''],
    ['', '', '', '', ''],
    ['', '', '', 'x', ''],
    ['', '', '', '', '']
  ]);
  assert.equal(spreadsheet.getFormattings(1, 0, 1, 1)[0][0].bold, false);
});

test('loadCSV() with merged cells overlapping existing merged cells', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 5, rowCount: 5 });

  spreadsheet.edit(edit => edit.mergeCells(1, 1, 2, 2));

  assert.throws(
    () => spreadsheet.edit(edit => edit.loadCSV({ values: '', merges: '2x2,-\r\n-,-' })),
    /^TypeError: Invalid merged cell at A1: Merged cells must not overlap/u
  );
  assert.deepEqual(spreadsheet.getMerges(), [{ x: 1, y: 1, width: 2, height: 2 }]);
});
