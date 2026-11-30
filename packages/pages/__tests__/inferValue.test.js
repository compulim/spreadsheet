import assert from 'node:assert/strict';
import { test } from 'node:test';

import { inferValue } from '../src/app/inferValue.ts';

test('numbers', () => {
  assert.equal(inferValue('42'), 42);
  assert.equal(inferValue(' -1.5 '), -1.5);
  assert.equal(inferValue('1e3'), 1000);
});

test('booleans', () => {
  assert.equal(inferValue('true'), true);
  assert.equal(inferValue('FALSE'), false);
});

test('strings', () => {
  assert.equal(inferValue('Apple'), 'Apple');
  assert.equal(inferValue('12 apples'), '12 apples');
});
