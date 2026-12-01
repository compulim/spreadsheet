import assert from 'node:assert/strict';
import { describe, test } from 'node:test';

import { SpreadsheetInputEvent } from '@compulim/spreadsheet';
import { MAX_SPREADSHEETS } from '../src/app/workbook/constants.ts';
const COLUMN_COUNT = 50;
const ROW_COUNT = 10_000;
import { getColumnName } from '../src/app/getColumnName.ts';
import { Workbook } from '../src/app/workbook/Workbook.ts';
import { Spreadsheet } from '@compulim/spreadsheet';
import { createZip, readZip } from '../src/app/zip.ts';

describe('Spreadsheet', () => {
  test('dimensions', () => {
    const spreadsheet = new Spreadsheet();

    assert.equal(spreadsheet.columnCount, COLUMN_COUNT);
    assert.equal(spreadsheet.rowCount, ROW_COUNT);
    assert.equal(COLUMN_COUNT, 50);
    assert.equal(ROW_COUNT, 10_000);
  });

  test('setValues and getValues', () => {
    const spreadsheet = new Spreadsheet();

    assert.throws(() => spreadsheet.getValues(0, 0, 0, 0), RangeError);
    assert.throws(() => spreadsheet.getValues(0, 0, 1, 0.5), RangeError);
    assert.throws(() => spreadsheet.getFormattings(0, 0, 0, 1), RangeError);
    assert.throws(() => spreadsheet.getMerges(0, 0, 1, 0), RangeError);

    spreadsheet.edit(edit => edit.setValues(0, 0, [['A1']]));
    spreadsheet.edit(edit => edit.setValues(2, 1, [[3]]));
    spreadsheet.edit(edit => edit.setValues(1, 3, [[true]]));

    assert.equal(spreadsheet.getValue(2, 1), 3);
    assert.equal(spreadsheet.getValue(49, 9999), undefined);
    assert.deepEqual(spreadsheet.getValues(0, 0, 3, 4), [
      ['A1', '', ''],
      ['', '', 3],
      ['', '', ''],
      ['', true, '']
    ]);

    spreadsheet.edit(edit => edit.setValues(1, 3, [['']]));
    spreadsheet.edit(edit => edit.setValues(2, 1, [[null]]));

    assert.deepEqual(spreadsheet.getValues(0, 0, 2, 2), [
      ['A1', ''],
      ['', '']
    ]);
    assert.deepEqual(spreadsheet.getValues(2, 1, 1, 1), [['']]);
    assert.throws(() => spreadsheet.getValues(49, 0, 2, 1), RangeError);
  });

  test('setValues with empty values clears cells', () => {
    const spreadsheet = new Spreadsheet();

    spreadsheet.edit(edit =>
      edit.setValues(0, 0, [
        [1, 2],
        [3, null]
      ])
    );
    spreadsheet.edit(edit => edit.setValues(0, 0, [['', null]]));

    assert.deepEqual(spreadsheet.getValues(0, 0, 2, 2), [
      ['', ''],
      [3, '']
    ]);
  });

  test('strings are trimmed and blank strings clear the cell', () => {
    const spreadsheet = new Spreadsheet();

    spreadsheet.edit(edit => edit.setValues(0, 0, [['  hello \n']]));
    assert.equal(spreadsheet.getValue(0, 0), 'hello');

    spreadsheet.edit(edit => edit.setValues(0, 0, [['   ', ' x ']]));
    assert.equal(spreadsheet.getValue(0, 0), undefined);
    assert.equal(spreadsheet.getValue(1, 0), 'x');

    spreadsheet.edit(edit => edit.setValues(1, 0, 1, 1, () => ' \t '));
    assert.equal(spreadsheet.getValue(1, 0), undefined);
    assert.equal(spreadsheet.toCSV(), '');
  });

  test('updater functions', () => {
    const spreadsheet = new Spreadsheet();
    const calls = [];

    spreadsheet.edit(edit => edit.setValues(0, 0, [[1]]));
    spreadsheet.edit(edit =>
      edit.setValues(0, 0, 1, 1, (value, x, y) => {
        calls.push([value, x, y]);

        return value + 1;
      })
    );
    spreadsheet.edit(edit => edit.setValues(1, 0, 1, 1, value => (value === undefined ? 'empty' : value)));

    assert.deepEqual(calls, [[1, 0, 0]]);
    assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [[2, 'empty']]);

    spreadsheet.edit(edit => edit.setValues(1, 1, 2, 2, (_, x, y) => x * 10 + y));
    assert.deepEqual(spreadsheet.getValues(1, 1, 2, 2), [
      [11, 21],
      [12, 22]
    ]);

    spreadsheet.edit(edit => edit.setValues(0, 0, 50, 10_000, () => ''));
    assert.equal(spreadsheet.toCSV(), '');
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, undefined, undefined, () => 1)), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, 1, 0, () => 1)), RangeError);
  });

  test('setValues requires a 2D array with all rows of the same length', () => {
    const spreadsheet = new Spreadsheet();

    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, [[1, 2], [3]])), TypeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, [1, 2])), TypeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, 'a')), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, [])), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, [[], []])), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, 1, 1, [[1]])), TypeError);
    assert.equal(spreadsheet.toCSV(), '');
  });

  test('column widths', () => {
    const spreadsheet = new Spreadsheet();
    const events = [];

    const version = spreadsheet.version;

    spreadsheet.addEventListener('columnwidthchange', ({ detail }) => events.push(detail.x));

    assert.equal(spreadsheet.getColumnWidth(0), 100);

    spreadsheet.setColumnWidth(2, 150);
    spreadsheet.setColumnWidth(2, 150);

    assert.equal(spreadsheet.getColumnWidth(2), 150);
    assert.deepEqual(events, [2]);
    assert.equal(spreadsheet.version, version);
    assert.throws(() => spreadsheet.setColumnWidth(50, 10), RangeError);
  });

  test('undo and redo', async () => {
    const tick = () => new Promise(resolve => setTimeout(resolve));
    const spreadsheet = new Spreadsheet();
    const history = spreadsheet;

    assert.equal(history.undo(), false);
    assert.equal(history.redo(), false);

    spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
    await tick();
    spreadsheet.edit(edit => edit.setValues(0, 0, [['b', 'c']]));
    await tick();

    assert.equal(history.canUndo, true);
    assert.equal(history.undo(), true);
    assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [['a', '']]);
    assert.equal(history.undo(), true);
    assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [['', '']]);
    assert.equal(history.undo(), false);

    assert.equal(history.redo(), true);
    assert.equal(history.redo(), true);
    assert.equal(history.redo(), false);
    assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [['b', 'c']]);

    history.undo();
    assert.equal(history.canRedo, true);
    spreadsheet.edit(edit => edit.setValues(1, 0, [[2]]));
    assert.equal(history.canRedo, false);
  });

  test('setValues validates input', () => {
    const spreadsheet = new Spreadsheet();

    assert.throws(() => spreadsheet.edit(edit => edit.setValues(50, 0, [[1]])), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 10_000, [[1]])), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(-1, 0, [[1]])), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0.5, 0, [[1]])), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, [[{}]])), TypeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setValues(0, 0, [[NaN]])), TypeError);

    spreadsheet.edit(edit => edit.setValues(49, 9999, [['last']]));
    assert.equal(spreadsheet.getValue(49, 9999), 'last');
  });

  test('input event', () => {
    const spreadsheet = new Spreadsheet();
    const events = [];

    spreadsheet.addEventListener('input', event => events.push(event));

    spreadsheet.edit(edit => edit.setValues(1, 2, [['x']]));
    spreadsheet.edit(edit => edit.setValues(1, 2, [['x']])); // No change, no event.
    spreadsheet.edit(edit => edit.setValues(1, 2, [[1]]));

    assert.equal(events.length, 2);
    assert.ok(events[0] instanceof SpreadsheetInputEvent);
    assert.equal(events[0].type, 'input');
    assert.equal(events[0].inputType, 'edit');
    assert.equal(events[0].spreadsheet, spreadsheet);
    assert.equal(events[0].load, false);
    assert.deepEqual(
      events.map(({ changes }) => changes),
      [
        [{ type: 'value', x: 1, y: 2, value: 'x', previousValue: '' }],
        [{ type: 'value', x: 1, y: 2, value: 1, previousValue: 'x' }]
      ]
    );
  });

  test('edit() is a transaction with a single input event', () => {
    const spreadsheet = new Spreadsheet();
    const events = [];

    spreadsheet.addEventListener('input', ({ changes }) => events.push(changes.map(({ type, x }) => [type, x])));

    spreadsheet.edit(edit => {
      edit.setValues(0, 0, [['a']]);
      edit.setFormattings(0, 0, [[{ bold: true }]]);
      spreadsheet.edit(nested => nested.setValues(1, 0, [['b']])); // Joins the outer transaction.
    });

    assert.deepEqual(events, [
      [
        ['value', 0],
        ['formatting', 0],
        ['value', 1]
      ]
    ]);
  });

  test('undo and redo restore the spreadsheet version', () => {
    const spreadsheet = new Spreadsheet();
    const v1 = spreadsheet.version;

    assert.equal(
      spreadsheet.edit(edit => edit.setValues(0, 0, [['a']])),
      undefined
    );

    const v2 = spreadsheet.version;

    assert.notEqual(v1, v2);

    spreadsheet.edit(edit => edit.setValues(0, 0, [['b']]));

    const v3 = spreadsheet.version;

    assert.equal(spreadsheet.undo(), true);
    assert.equal(spreadsheet.version, v2);
    assert.equal(spreadsheet.getValue(0, 0), 'a');

    assert.equal(spreadsheet.undo(), true);
    assert.equal(spreadsheet.version, v1);
    assert.equal(spreadsheet.getValue(0, 0), undefined);

    assert.equal(spreadsheet.redo(), true);
    assert.equal(spreadsheet.redo(), true);
    assert.equal(spreadsheet.version, v3);
    assert.equal(spreadsheet.getValue(0, 0), 'b');
  });

  test('edit() without changes keeps the version', () => {
    const spreadsheet = new Spreadsheet();
    const version = spreadsheet.version;

    spreadsheet.edit(() => {});

    assert.equal(spreadsheet.version, version);
  });

  test('edit() rolls back when the callback throws', () => {
    const spreadsheet = new Spreadsheet();
    let count = 0;

    spreadsheet.edit(edit => edit.setValues(0, 0, [['keep']]));
    spreadsheet.addEventListener('input', () => count++);

    assert.throws(
      () =>
        spreadsheet.edit(edit => {
          edit.setValues(0, 0, [['changed']]);
          edit.setFormattings(0, 0, [[{ bold: true }]]);
          edit.setBorder(0, 0, 1, 1, new Set(['outside']));
          edit.mergeCells(0, 0, 2);
          throw new Error('oops');
        }),
      /oops/
    );

    assert.equal(count, 0);
    assert.equal(spreadsheet.getValue(0, 0), 'keep');
    assert.equal(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, false);
    assert.equal(spreadsheet.getBorder(0, 0).top, false);
    assert.deepEqual(spreadsheet.getMerges(), []);
  });

  test('editing functions are only available inside edit()', () => {
    const spreadsheet = new Spreadsheet();
    let leaked;

    spreadsheet.edit(edit => (leaked = edit));

    assert.throws(() => leaked.setValues(0, 0, [['x']]), /only be used inside/);
    assert.equal(spreadsheet.getValue(0, 0), undefined);

    for (const name of [
      'setValue',
      'setValues',
      'setFormattings',
      'setBorder',
      'mergeCells',
      'unmergeCells',
      'loadCSV'
    ]) {
      assert.equal(name in spreadsheet, false, name);
    }
  });

  test('CSV round trip', () => {
    const spreadsheet = new Spreadsheet();

    spreadsheet.edit(edit => edit.setValues(0, 0, [['Name, "quoted"']]));
    spreadsheet.edit(edit => edit.setValues(1, 0, [[42]]));
    spreadsheet.edit(edit => edit.setValues(2, 1, [[false]]));

    const csv = spreadsheet.toCSV();

    assert.equal(csv, '"Name, ""quoted""",42,\r\n,,FALSE\r\n');
    assert.deepEqual(Spreadsheet.fromCSV(csv).getValues(0, 0, 6, 6), spreadsheet.getValues(0, 0, 6, 6));

    const loaded = new Spreadsheet();
    const history = loaded;

    loaded.edit(edit => edit.loadCSV(csv));
    assert.equal(history.canUndo, false);
  });

  test('CSV with rows of different lengths', () => {
    const spreadsheet = Spreadsheet.fromCSV('a,b\nc\n\nd,e,f');

    assert.deepEqual(spreadsheet.getValues(0, 0, 3, 4), [
      ['a', 'b', ''],
      ['c', '', ''],
      ['', '', ''],
      ['d', 'e', 'f']
    ]);
  });

  test('CSV larger than spreadsheet is clipped', () => {
    const csv = Array.from({ length: 10_005 }, () => new Array(55).fill(1).join(',')).join('\n');
    const spreadsheet = Spreadsheet.fromCSV(csv);

    assert.equal(spreadsheet.getValue(49, 9999), 1);
    assert.equal(spreadsheet.toCSV().split('\r\n').length - 1, 10_000);
  });
});

describe('Workbook', () => {
  test('is an EventTarget re-dispatching beforeinput and input', () => {
    const workbook = new Workbook();
    const spreadsheet = workbook.addSpreadsheet();
    const events = [];

    assert.ok(workbook instanceof EventTarget);
    assert.equal(workbook.getSpreadsheetName(spreadsheet), 'Sheet1');

    workbook.addEventListener('beforeinput', event => events.push(event));
    workbook.addEventListener('input', event => events.push(event));
    spreadsheet.edit(edit => edit.setValues(0, 0, [['hello']]));

    assert.deepEqual(
      events.map(({ cancelable, type }) => [type, cancelable]),
      [
        ['beforeinput', true],
        ['input', false]
      ]
    );
    assert.ok(events[0] instanceof SpreadsheetInputEvent);
    assert.equal(events[0].spreadsheet, spreadsheet);
    assert.equal(events[0].changes[0].value, 'hello');

    workbook.removeSpreadsheet(spreadsheet);
    spreadsheet.edit(edit => edit.setValues(0, 0, [['bye']]));

    assert.equal(events.length, 2);
  });

  test('calling preventDefault() on the re-dispatched beforeinput cancels the transaction', () => {
    const workbook = new Workbook();
    const spreadsheet = workbook.addSpreadsheet();

    workbook.addEventListener('beforeinput', event => event.preventDefault());
    spreadsheet.edit(edit => edit.setValues(0, 0, [['hello']]));

    assert.equal(spreadsheet.getValue(0, 0), undefined);
    assert.equal(spreadsheet.canUndo, false);
  });

  test('up to 50 spreadsheets with unique names', () => {
    const workbook = new Workbook();

    for (let index = 0; index < MAX_SPREADSHEETS; index++) {
      workbook.addSpreadsheet();
    }

    assert.equal(workbook.spreadsheets.length, 50);
    assert.equal(new Set(workbook.spreadsheets.map(spreadsheet => workbook.getSpreadsheetName(spreadsheet))).size, 50);
    assert.throws(() => workbook.addSpreadsheet(), RangeError);

    workbook.removeSpreadsheet(0);

    assert.throws(() => workbook.addSpreadsheet('sheet2'), TypeError);
  });

  test('rename', () => {
    const workbook = new Workbook();
    const sheet1 = workbook.addSpreadsheet();
    const sheet2 = workbook.addSpreadsheet();
    const events = [];

    workbook.addEventListener('spreadsheetrename', event => events.push(event));

    assert.throws(() => workbook.renameSpreadsheet(sheet2, 'SHEET1'), TypeError);
    assert.throws(() => workbook.renameSpreadsheet(sheet2, 'a/b'), TypeError);
    assert.throws(() => workbook.addSpreadsheet(''), TypeError);
    assert.throws(() => workbook.addSpreadsheet('x'.repeat(32)), TypeError);

    workbook.renameSpreadsheet(sheet1, 'Data');

    assert.equal(workbook.getSpreadsheet('data'), sheet1);
    assert.equal(events.length, 1);
    assert.equal(events[0].previousName, 'Sheet1');
  });

  test('ZIP round trip', async () => {
    const workbook = new Workbook();
    const first = workbook.addSpreadsheet('First');
    const second = workbook.addSpreadsheet('第二');

    workbook.addSpreadsheet('Empty');
    first.edit(edit => edit.setValues(0, 0, [['a']]));
    first.edit(edit => edit.setValues(3, 2, [[1.25]]));
    second.edit(edit => edit.setValues(49, 9999, [[true]]));

    const zip = await workbook.toZip();
    const loaded = await Workbook.fromZip(zip);

    assert.deepEqual(
      loaded.spreadsheets.map(spreadsheet => loaded.getSpreadsheetName(spreadsheet)),
      ['First', '第二', 'Empty']
    );
    assert.equal(loaded.spreadsheets[0].toCSV(), first.toCSV());
    assert.equal(loaded.spreadsheets[1].getValue(49, 9999), true);
    assert.equal(loaded.spreadsheets[2].toCSV(), '');
  });

  test('fromZip ignores non-CSV files and folders', async () => {
    const encoder = new TextEncoder();
    const zip = await createZip([
      { name: 'folder/Sales.CSV', data: encoder.encode('1,2\n') },
      { name: 'readme.txt', data: encoder.encode('hi') },
      { name: '__MACOSX/folder/._Sales.CSV', data: encoder.encode('junk') }
    ]);

    const workbook = await Workbook.fromZip(zip);

    assert.deepEqual(
      workbook.spreadsheets.map(spreadsheet => workbook.getSpreadsheetName(spreadsheet)),
      ['Sales']
    );
    assert.deepEqual(workbook.spreadsheets[0].getValues(0, 0, 3, 1), [[1, 2, '']]);
  });

  test('ZIP round trip with multiple CSV files', async () => {
    const workbook = new Workbook();
    const first = workbook.addSpreadsheet('First');

    workbook.addSpreadsheet('Empty');
    first.edit(edit => {
      edit.setValues(0, 0, [['a', 'b']]);
      edit.setFormattings(0, 0, [[{ bold: true, italic: true }]]);
      edit.setBorder(1, 0, 1, 1, new Set(['top', 'left']));
      edit.setAllowedValues(1, 0, ['', 'b', 123, true]);
      edit.mergeCells(0, 1, 2, 1);
    });
    first.setColumnWidth(2, 50);

    const zip = await workbook.toZip({ multiple: true });
    // Keeps the byte order mark.
    const decoder = new TextDecoder('utf-8', { ignoreBOM: true });
    const entries = Object.fromEntries((await readZip(zip)).map(({ name, data }) => [name, decoder.decode(data)]));

    assert.deepEqual(Object.keys(entries), [
      'First.csv',
      'First.formattings.csv',
      'First.borders.csv',
      'First.merges.csv',
      'First.allowedValues.csv',
      'First.columnWidths.csv',
      'Empty.csv',
      'Empty.formattings.csv',
      'Empty.borders.csv',
      'Empty.merges.csv',
      'Empty.allowedValues.csv',
      'Empty.columnWidths.csv'
    ]);
    assert.equal(entries['First.csv'], '\ufeffa,b,\r\n,,\r\n');
    assert.equal(entries['First.formattings.csv'], '\ufeff"{""bold"":true,""italic"":true}",,\r\n,,\r\n');
    assert.equal(entries['First.borders.csv'], '\ufeff,top left,\r\n,,\r\n');
    assert.equal(entries['First.merges.csv'], '\ufeff,,\r\n2x1,-,\r\n');
    assert.equal(entries['First.allowedValues.csv'], '\ufeff,"["""",""b"",123,true]",\r\n,,\r\n');
    assert.equal(entries['First.columnWidths.csv'], '\ufeff100,100,50\r\n');

    const loaded = await Workbook.fromZip(zip);

    assert.deepEqual(
      loaded.spreadsheets.map(spreadsheet => loaded.getSpreadsheetName(spreadsheet)),
      ['First', 'Empty']
    );
    assert.deepEqual(loaded.spreadsheets[0].toCSV({ multiple: true }), first.toCSV({ multiple: true }));
    assert.equal(loaded.spreadsheets[0].getColumnWidth(2), 50);
    assert.deepEqual(loaded.spreadsheets[0].getMerges(), [{ x: 0, y: 1, width: 2, height: 1 }]);
    assert.equal(loaded.spreadsheets[1].toCSV(), '');
  });

  test('without values CSV, other CSV files are loaded as spreadsheets', async () => {
    const encoder = new TextEncoder();
    const zip = await createZip([
      { name: 'Data.Borders.csv', data: encoder.encode('top\n') },
      { name: 'sales.borders.CSV', data: encoder.encode('left\n') },
      { name: 'folder/Sales.csv', data: encoder.encode('1\n') }
    ]);

    const workbook = await Workbook.fromZip(zip);

    assert.deepEqual(
      workbook.spreadsheets.map(spreadsheet => workbook.getSpreadsheetName(spreadsheet)),
      ['Data.Borders', 'Sales']
    );
    assert.equal(workbook.spreadsheets[0].getValue(0, 0), 'top');
    assert.deepEqual(workbook.spreadsheets[1].getBorder(0, 0), { top: false, right: false, bottom: false, left: true });
  });

  test('CSV files of the same name in different folders are separate spreadsheets', async () => {
    const encoder = new TextEncoder();
    const zip = await createZip([
      { name: 'a/Sales.csv', data: encoder.encode('1\n') },
      { name: 'b/Sales.csv', data: encoder.encode('2\n') }
    ]);

    const workbook = await Workbook.fromZip(zip);

    assert.deepEqual(
      workbook.spreadsheets.map(spreadsheet => workbook.getSpreadsheetName(spreadsheet)),
      ['Sales', 'Sales (2)']
    );
  });
});

test('getColumnName', () => {
  assert.equal(getColumnName(0), 'A');
  assert.equal(getColumnName(25), 'Z');
  assert.equal(getColumnName(26), 'AA');
  assert.equal(getColumnName(49), 'AX');
  assert.equal(getColumnName(701), 'ZZ');
  assert.equal(getColumnName(702), 'AAA');
});

describe('Spreadsheet borders', () => {
  const range = { x: 1, y: 1, width: 2, height: 2 };
  const none = { top: false, right: false, bottom: false, left: false };

  for (const side of /** @type {const} */ (['left', 'right', 'top', 'bottom'])) {
    test(side, () => {
      const spreadsheet = new Spreadsheet();

      spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set([side])));

      for (let y = 1; y <= 2; y++) {
        for (let x = 1; x <= 2; x++) {
          const expected =
            (side === 'left' && x === 1) ||
            (side === 'right' && x === 2) ||
            (side === 'top' && y === 1) ||
            (side === 'bottom' && y === 2);

          assert.deepEqual(spreadsheet.getBorder(x, y), {
            ...none,
            [side]: expected
          });
        }
      }
    });
  }

  test('outside, inside and unset', () => {
    const spreadsheet = new Spreadsheet();
    let count = 0;

    spreadsheet.addEventListener('input', ({ changes }) => (count += changes.length));
    spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['outside'])));

    assert.deepEqual(spreadsheet.getBorder(1, 1), {
      ...none,
      top: true,
      left: true
    });
    assert.deepEqual(spreadsheet.getBorder(2, 2), {
      ...none,
      bottom: true,
      right: true
    });
    // One change per stored edge (left/top) changed: 4 on the left/top edges, 4 on the right/bottom neighbors.
    assert.equal(count, 8);

    spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['inside'])));
    assert.deepEqual(spreadsheet.getBorder(1, 2), {
      top: true,
      right: true,
      bottom: true,
      left: true
    });

    spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['outside']), false));
    assert.deepEqual(spreadsheet.getBorder(1, 1), {
      ...none,
      right: true,
      bottom: true
    });
    assert.deepEqual(spreadsheet.getBorder(0, 1), none);

    spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['inside']), false));
    assert.deepEqual(spreadsheet.getBorder(1, 2), none);
  });

  test('a Set of edges is applied in a single call', () => {
    const spreadsheet = new Spreadsheet();

    spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['top', 'left'])));
    assert.deepEqual(spreadsheet.getBorder(1, 1), {
      ...none,
      top: true,
      left: true
    });
    assert.deepEqual(spreadsheet.getBorder(2, 2), none);

    spreadsheet.edit(edit =>
      edit.setBorder(range.x, range.y, range.width, range.height, new Set(['outside', 'inside']))
    );
    assert.deepEqual(spreadsheet.getBorder(1, 1), {
      top: true,
      right: true,
      bottom: true,
      left: true
    });
    assert.deepEqual(spreadsheet.getBorder(2, 2), {
      top: true,
      right: true,
      bottom: true,
      left: true
    });
  });

  test('whole column and whole row', () => {
    const spreadsheet = new Spreadsheet();

    assert.throws(() => spreadsheet.edit(edit => edit.setBorder(0, 0, 0, 1, new Set(['left']))), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setBorder(0, 0, 1, 0, new Set(['left']))), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setBorder(0, 0, undefined, 1, new Set(['left']))), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setBorder(undefined, 0, 1, 1, new Set(['left']))), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setBorder(0, undefined, 1, 1, new Set(['left']))), RangeError);
    assert.throws(() => spreadsheet.edit(edit => edit.setBorder(0, 0, -Infinity, 1, new Set(['left']))), RangeError);

    spreadsheet.edit(edit => edit.setBorder(2, undefined, 1, Infinity, new Set(['left'])));
    spreadsheet.edit(edit => edit.setBorder(2, 0, 1, Infinity, new Set(['right'])));
    assert.deepEqual(spreadsheet.getBorder(2, 0), {
      ...none,
      left: true,
      right: true
    });
    assert.deepEqual(spreadsheet.getBorder(2, spreadsheet.rowCount - 1), {
      ...none,
      left: true,
      right: true
    });

    spreadsheet.edit(edit => edit.setBorder(undefined, 4, Infinity, 1, new Set(['top'])));
    spreadsheet.edit(edit => edit.setBorder(0, 4, Infinity, 1, new Set(['bottom'])));
    assert.deepEqual(spreadsheet.getBorder(0, 4), {
      ...none,
      top: true,
      bottom: true
    });
    assert.deepEqual(spreadsheet.getBorder(spreadsheet.columnCount - 1, 4), {
      ...none,
      top: true,
      bottom: true
    });
  });

  test('Infinity spans to the end of the rows and columns', () => {
    const spreadsheet = new Spreadsheet({ columnCount: 4, rowCount: 4 });

    spreadsheet.edit(edit => edit.setBorder(1, undefined, 2, Infinity, new Set(['outside'])));
    assert.deepEqual(spreadsheet.getBorder(1, 0), { ...none, top: true, left: true });
    assert.deepEqual(spreadsheet.getBorder(2, 3), { ...none, right: true });
    assert.deepEqual(spreadsheet.getBorder(0, 0), { ...none, right: true });

    spreadsheet.edit(edit => edit.setBorder(2, 2, Infinity, Infinity, new Set(['inside'])));
    assert.deepEqual(spreadsheet.getBorder(3, 3), { ...none, top: true, left: true });

    spreadsheet.edit(edit =>
      edit.setBorder(undefined, undefined, Infinity, Infinity, new Set(['outside', 'inside']), false)
    );
    assert.deepEqual(spreadsheet.getBorder(2, 2), none);
  });

  test('right and bottom are shared with the next cell, and skipped on the last column and row', () => {
    const spreadsheet = new Spreadsheet();
    const lastX = spreadsheet.columnCount - 1;
    const lastY = spreadsheet.rowCount - 1;

    spreadsheet.edit(edit => edit.setBorder(0, 0, 1, 1, new Set(['right', 'bottom'])));
    assert.deepEqual(spreadsheet.getBorder(1, 0), { ...none, left: true });
    assert.deepEqual(spreadsheet.getBorder(0, 1), { ...none, top: true });

    spreadsheet.edit(edit => edit.setBorder(1, 0, 1, 1, new Set(['left']), false));
    assert.deepEqual(spreadsheet.getBorder(0, 0), { ...none, bottom: true });

    spreadsheet.edit(edit => edit.setBorder(lastX, lastY, 1, 1, new Set(['right', 'bottom'])));
    assert.deepEqual(spreadsheet.getBorder(lastX, lastY), none);
  });
});

test('Spreadsheet formatting', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 3, rowCount: 3 });
  const events = [];

  spreadsheet.edit(edit =>
    edit.setValues(0, 0, [
      [1, 2, 3],
      [4, 5, 6],
      [7, 8, 9]
    ])
  );
  spreadsheet.addEventListener('input', ({ changes }) =>
    events.push(...changes.filter(({ type }) => type === 'formatting').map(({ x, y }) => [x, y]))
  );

  assert.deepStrictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0], {
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    align: undefined,
    highlight: undefined,
    format: undefined
  });

  spreadsheet.edit(edit => edit.setFormattings(0, 2, [[{ align: 'left' }]]));
  assert.strictEqual(spreadsheet.getFormattings(0, 2, 1, 1)[0][0].align, 'left');
  spreadsheet.edit(edit => edit.setFormattings(0, 2, [[null]]));
  events.length = 0;

  spreadsheet.edit(edit => edit.setFormattings(1, 1, [[{ bold: true, underline: true, align: 'center' }]]));
  assert.deepStrictEqual(spreadsheet.getFormattings(1, 1, 1, 1)[0][0], {
    bold: true,
    italic: false,
    underline: true,
    strikethrough: false,
    align: 'center',
    highlight: undefined,
    format: undefined
  });
  assert.deepStrictEqual(events, [[1, 1]]);

  spreadsheet.edit(edit => edit.setFormattings(1, 1, 1, 1, formatting => ({ ...formatting, bold: true })));
  assert.strictEqual(events.length, 1);

  spreadsheet.edit(edit => edit.setFormattings(0, 0, 2, 2, formatting => ({ ...formatting, italic: true })));
  assert.deepStrictEqual(
    spreadsheet.getFormattings(0, 0, 2, 2).map(row => row.map(({ italic, align }) => [italic, align])),
    [
      [
        [true, undefined],
        [true, undefined]
      ],
      [
        [true, undefined],
        [true, 'center']
      ]
    ]
  );

  spreadsheet.edit(edit => edit.setFormattings(1, 1, [[null, { strikethrough: true, align: 'right' }]]));
  assert.deepStrictEqual(spreadsheet.getFormattings(1, 1, 1, 1)[0][0].bold, false);
  assert.deepStrictEqual(spreadsheet.getFormattings(2, 1, 1, 1)[0][0].align, 'right');

  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, [[{ align: 'justify' }]])), TypeError);

  spreadsheet.edit(edit => edit.setFormattings(0, 0, [[{ highlight: { background: '#c6efce', color: '' } }]]));
  assert.deepStrictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].highlight, { background: '#c6efce', color: '' });
  spreadsheet.edit(edit => edit.setFormattings(0, 0, 1, 1, formatting => ({ ...formatting, highlight: undefined })));
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].highlight, undefined);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, [[{ highlight: 1 }]])), TypeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, [[{ highlight: 'green' }]])), TypeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, [[{ highlight: '#c6efce/' }]])), TypeError);
  assert.throws(
    () => spreadsheet.edit(edit => edit.setFormattings(0, 0, [[{ highlight: { background: 'green', color: '' } }]])),
    TypeError
  );

  spreadsheet.edit(edit => edit.setFormattings(0, 0, [[{ format: 'currency' }]]));
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].format, 'currency');
  spreadsheet.edit(edit => edit.setFormattings(0, 0, 1, 1, formatting => ({ ...formatting, format: undefined })));
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].format, undefined);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, [[{ format: 'scientific' }]])), TypeError);

  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, () => null)), RangeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, 1, 1, [[{ bold: true }]])), TypeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, 1, -1, () => null)), RangeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, [])), RangeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, [[]])), RangeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, [[null], [null, null]])), TypeError);
  assert.throws(() => spreadsheet.edit(edit => edit.setFormattings(0, 0, [null])), TypeError);
});

test('Spreadsheet formatting is not kept on empty cells', () => {
  const spreadsheet = new Spreadsheet({ columnCount: 3, rowCount: 3 });

  spreadsheet.edit(edit => edit.setValues(0, 0, [['a']]));
  spreadsheet.edit(edit => edit.setFormattings(0, 0, 2, 1, () => ({ bold: true })));
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, true);
  assert.strictEqual(spreadsheet.getFormattings(1, 0, 1, 1)[0][0].bold, false);

  const events = [];

  spreadsheet.addEventListener('input', ({ changes }) =>
    events.push(...changes.filter(({ type }) => type === 'formatting').map(({ x, y }) => [x, y]))
  );
  spreadsheet.edit(edit => edit.setValues(0, 0, [['']]));
  assert.deepStrictEqual(events, [[0, 0]]);

  spreadsheet.edit(edit => edit.setValues(0, 0, [['b']]));
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, false);
});

test('Spreadsheet undo/redo formatting', async () => {
  const nextTask = () => new Promise(resolve => setTimeout(resolve));
  const spreadsheet = new Spreadsheet({ columnCount: 3, rowCount: 3 });
  const history = spreadsheet;

  spreadsheet.edit(edit => edit.setValues(0, 0, [['ABC']]));
  await nextTask();
  spreadsheet.edit(edit => edit.setFormattings(0, 0, [[{ bold: true }]]));
  await nextTask();

  assert.strictEqual(history.undo(), true);
  assert.strictEqual(spreadsheet.getValue(0, 0), 'ABC');
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, false);

  assert.strictEqual(history.undo(), true);
  assert.strictEqual(spreadsheet.getValue(0, 0), undefined);

  history.redo();
  history.redo();
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, true);
  await nextTask();

  // Deleting a formatted value, then undo, restores both value and formatting.
  spreadsheet.edit(edit => edit.setValues(0, 0, [['']]));
  await nextTask();
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, false);
  history.undo();
  assert.strictEqual(spreadsheet.getValue(0, 0), 'ABC');
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, true);
  history.redo();
  assert.strictEqual(spreadsheet.getValue(0, 0), undefined);
  assert.strictEqual(spreadsheet.getFormattings(0, 0, 1, 1)[0][0].bold, false);
});
