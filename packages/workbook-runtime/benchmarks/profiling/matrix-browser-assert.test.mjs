import assert from 'node:assert/strict';
import test from 'node:test';
import browserAssert from './matrix-browser-assert.mjs';

test('browser matrix compares equal dependency records independent of key insertion order', () => {
  browserAssert.deepEqual([{sheet: 'SHEET1', top: 0, left: 2, bottom: 0, right: 2}],
    [{sheet: 'SHEET1', top: 0, bottom: 0, left: 2, right: 2}]);
  browserAssert.equal(3, 3);
  browserAssert(true);
});

test('browser matrix still rejects wrong bounds, missing fields, array length and read order', () => {
  const first = {sheet: 'SHEET1', top: 0, left: 2, bottom: 0, right: 2}, second = {...first, top: 1, bottom: 1};
  for (const actual of [[{...first, right: 3}, second], [{sheet: 'SHEET1'}, second], [first], [second, first]])
    assert.throws(() => browserAssert.deepEqual(actual, [first, second]), /Browser matrix assertion failed/);
  assert.throws(() => browserAssert.equal(3, 4), /Browser matrix assertion failed/);
  assert.throws(() => browserAssert(false), /Browser matrix assertion failed/);
});
