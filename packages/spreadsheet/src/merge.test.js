import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Spreadsheet } from './Spreadsheet.ts';
import { SpreadsheetHistory } from './SpreadsheetHistory.ts';

test('mergeCells concatenates values into the first cell and keeps its formatting', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.setValues(1, 1, undefined, undefined, [['a', 1, true]]));
  spreadsheet.edit(edit => edit.setFormattings(1, 1, [[{ bold: true }, { italic: true }]]));
  spreadsheet.edit(edit => edit.mergeCells(1, 1, 3));

  assert.deepEqual(spreadsheet.getValues(1, 1, 3, 1), [['a 1 TRUE', '', '']]);
  assert.equal(spreadsheet.getFormattings(1, 1, 1, 1)[0][0].bold, true);
  assert.deepEqual(spreadsheet.getMerges(2, 1, 1, 1), [{ x: 1, y: 1, width: 3, height: 1 }]);
  assert.deepEqual(spreadsheet.getMerges(), [{ x: 1, y: 1, width: 3, height: 1 }]);
  assert.deepEqual(spreadsheet.getMerges(4, 1, 1, 1), []);
  assert.deepEqual(spreadsheet.getMerges(1, 2, 1, 1), []);
});

test('a single value keeps its type', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.setValue(2, 0, 42));
  spreadsheet.edit(edit => edit.mergeCells(0, 0, 3));

  assert.equal(spreadsheet.getValue(0, 0), 42);
});

test('unmergeCells keeps content in the first cell', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.setValues(0, 0, undefined, undefined, [['a', 'b']]));
  spreadsheet.edit(edit => edit.mergeCells(0, 0, 2));
  spreadsheet.edit(edit => edit.unmergeCells(1, 0));

  assert.deepEqual(spreadsheet.getMerges(0, 0, 1, 1), []);
  assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [['a b', '']]);
});

test('merging removes inner borders and keeps outer borders', () => {
  const spreadsheet = new Spreadsheet();
  const range = { x: 1, y: 1, width: 3, height: 1 };

  spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['outside', 'inside'])));
  spreadsheet.edit(edit => edit.mergeCells(1, 1, 3));

  assert.deepEqual(spreadsheet.getBorder(1, 1), {
    top: true,
    right: false,
    bottom: true,
    left: true
  });
  assert.deepEqual(spreadsheet.getBorder(3, 1), {
    top: true,
    right: true,
    bottom: true,
    left: false
  });

  spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['inside'])));
  assert.equal(spreadsheet.getBorder(2, 1).left, false);
});

test('overlapping merges are combined', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.mergeCells(0, 0, 2));
  spreadsheet.edit(edit => edit.mergeCells(1, 0, 3));

  assert.deepEqual(spreadsheet.getMerges(), [{ x: 0, y: 0, width: 4, height: 1 }]);
});

test('getMerges returns all merges', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.mergeCells(1, 1, 2));
  spreadsheet.edit(edit => edit.mergeCells(2, 3, 3));

  assert.deepEqual(
    spreadsheet.getMerges().sort((a, b) => a.y - b.y),
    [
      { x: 1, y: 1, width: 2, height: 1 },
      { x: 2, y: 3, width: 3, height: 1 }
    ]
  );
});

test('merge is undoable', async () => {
  const spreadsheet = new Spreadsheet();
  const history = new SpreadsheetHistory(spreadsheet);

  spreadsheet.edit(edit => edit.setValues(0, 0, undefined, undefined, [['a', 'b']]));
  await Promise.resolve();
  spreadsheet.edit(edit => edit.mergeCells(0, 0, 2));
  history.undo();

  assert.deepEqual(spreadsheet.getMerges(0, 0, 1, 1), []);
  assert.deepEqual(spreadsheet.getValues(0, 0, 2, 1), [['a', 'b']]);

  history.redo();
  assert.deepEqual(spreadsheet.getMerges(1, 0, 1, 1), [{ x: 0, y: 0, width: 2, height: 1 }]);
});

test('merge uses the formatting of the first non-empty cell', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.setValues(1, 1, undefined, undefined, [['', 'b', 'c']]));
  spreadsheet.edit(edit => edit.setFormattings(1, 1, [[null, { italic: true }, { bold: true }]]));
  spreadsheet.edit(edit => edit.mergeCells(1, 1, 3));

  assert.deepEqual(spreadsheet.getValues(1, 1, 3, 1), [['b c', '', '']]);
  assert.equal(spreadsheet.getFormattings(1, 1, 1, 1)[0][0].italic, true);
  assert.equal(spreadsheet.getFormattings(1, 1, 1, 1)[0][0].bold, false);
});

test('undo of merge restores inner borders', async () => {
  const spreadsheet = new Spreadsheet();
  const history = new SpreadsheetHistory(spreadsheet);

  spreadsheet.edit(edit => edit.setBorder(1, 1, 3, 1, new Set(['outside', 'inside'])));
  await Promise.resolve();
  spreadsheet.edit(edit => edit.mergeCells(1, 1, 3));
  assert.equal(spreadsheet.getBorder(2, 1).left, false);
  await Promise.resolve();
  history.undo();

  assert.equal(spreadsheet.getBorder(2, 1).left, true);
  assert.equal(spreadsheet.getBorder(3, 1).left, true);
  assert.deepEqual(spreadsheet.getMerges(1, 1, 1, 1), []);
  history.redo();
  assert.equal(spreadsheet.getBorder(2, 1).left, false);
});

test('CSV keeps merged content in the first cell', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.setValues(1, 1, undefined, undefined, [['a', 'b', 'c', 'e']]));
  spreadsheet.edit(edit => edit.mergeCells(1, 1, 3));

  assert.equal(spreadsheet.toCSV().split(/\r?\n/)[1], ',a b c,,,e');
});

test('setBorder is undoable', async () => {
  const spreadsheet = new Spreadsheet();
  const history = new SpreadsheetHistory(spreadsheet);
  const range = { x: 1, y: 1, width: 2, height: 2 };

  spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['outside', 'inside'])));
  await Promise.resolve();
  spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['inside']), false));
  await Promise.resolve();

  assert.equal(spreadsheet.getBorder(2, 1).left, false);
  history.undo();
  assert.equal(spreadsheet.getBorder(2, 1).left, true);
  history.undo();
  assert.deepEqual(spreadsheet.getBorder(1, 1), {
    top: false,
    right: false,
    bottom: false,
    left: false
  });
  assert.equal(history.undo(), false);
  history.redo();
  assert.deepEqual(spreadsheet.getBorder(1, 1), {
    top: true,
    right: true,
    bottom: true,
    left: true
  });
});

test('mergeCells merges vertically', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.setValues(1, 1, undefined, undefined, [['a'], ['b'], ['c']]));
  spreadsheet.edit(edit => edit.mergeCells(1, 1, 1, 3));

  assert.deepEqual(spreadsheet.getValues(1, 1, 1, 3), [['a b c'], [''], ['']]);
  assert.deepEqual(spreadsheet.getMerges(1, 3, 1, 1), [{ x: 1, y: 1, width: 1, height: 3 }]);
  assert.deepEqual(spreadsheet.getMerges(1, 4, 1, 1), []);
});

test('mergeCells merges a rectangle and removes inner borders', () => {
  const spreadsheet = new Spreadsheet();
  const range = { x: 0, y: 0, width: 2, height: 2 };

  spreadsheet.edit(edit =>
    edit.setValues(0, 0, undefined, undefined, [
      ['a', 'b'],
      ['c', 'd']
    ])
  );
  spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['outside', 'inside'])));
  spreadsheet.edit(edit => edit.mergeCells(0, 0, 2, 2));

  assert.deepEqual(spreadsheet.getValues(0, 0, 2, 2), [
    ['a b c d', ''],
    ['', '']
  ]);
  assert.deepEqual(spreadsheet.getMerges(1, 1, 1, 1), [{ x: 0, y: 0, width: 2, height: 2 }]);
  assert.deepEqual(spreadsheet.getBorder(0, 0), {
    top: true,
    right: false,
    bottom: false,
    left: true
  });
  assert.deepEqual(spreadsheet.getBorder(1, 1), {
    top: false,
    right: true,
    bottom: true,
    left: false
  });

  spreadsheet.edit(edit => edit.setBorder(range.x, range.y, range.width, range.height, new Set(['inside'])));
  assert.equal(spreadsheet.getBorder(0, 1).top, false);
});

test('overlapping rectangular merges are combined', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.mergeCells(0, 0, 2, 2));
  spreadsheet.edit(edit => edit.mergeCells(1, 1, 2, 2));
  spreadsheet.edit(edit => edit.mergeCells(3, 0, 1, 2));
  spreadsheet.edit(edit => edit.mergeCells(2, 1, 2, 1));

  assert.deepEqual(spreadsheet.getMerges(), [{ x: 0, y: 0, width: 4, height: 3 }]);
});

test('getMerges returns merges intersecting a range', () => {
  const spreadsheet = new Spreadsheet();

  spreadsheet.edit(edit => edit.mergeCells(1, 1, 2, 2));
  spreadsheet.edit(edit => edit.mergeCells(5, 5, 1, 3));

  assert.deepEqual(spreadsheet.getMerges(0, 2, 10, 1), [{ x: 1, y: 1, width: 2, height: 2 }]);
  assert.deepEqual(spreadsheet.getMerges(5, 7, 1, 1), [{ x: 5, y: 5, width: 1, height: 3 }]);
  assert.deepEqual(spreadsheet.getMerges(3, 0, 2, 10), []);
});

test('rectangular merge is undoable', async () => {
  const spreadsheet = new Spreadsheet();
  const history = new SpreadsheetHistory(spreadsheet);

  spreadsheet.edit(edit => edit.mergeCells(0, 0, 2, 1));
  await Promise.resolve();
  spreadsheet.edit(edit => edit.mergeCells(1, 0, 1, 3));

  assert.deepEqual(spreadsheet.getMerges(), [{ x: 0, y: 0, width: 2, height: 3 }]);
  history.undo();
  assert.deepEqual(spreadsheet.getMerges(), [{ x: 0, y: 0, width: 2, height: 1 }]);
  history.redo();
  assert.deepEqual(spreadsheet.getMerges(), [{ x: 0, y: 0, width: 2, height: 3 }]);
});

test('merge change has the new and previous size of the merged cell', () => {
  const spreadsheet = new Spreadsheet();
  const events = [];

  spreadsheet.addEventListener('change', ({ changes }) =>
    events.push(
      ...changes.map(({ x, y, merge, previousMerge }) => ({
        x,
        y,
        ...(merge || previousMerge)
      }))
    )
  );
  spreadsheet.edit(edit => edit.mergeCells(1, 2, 3, 4));
  spreadsheet.edit(edit => edit.unmergeCells(2, 3));

  assert.deepEqual(events, [
    { x: 1, y: 2, width: 3, height: 4 },
    { x: 1, y: 2, width: 3, height: 4 }
  ]);
});
