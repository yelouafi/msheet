import {expect, it} from "vitest";
import {deleteNumeric, findNumeric, numericEntries, changeNumeric, setNumeric, type NumericChange, type NumericTree} from "../internal/numeric-tree";

it("preserves point-update semantics and ownership for single-cell batches", () => {
  const value = {value: 1}, leaf = setNumeric(null, 1, value);
  const bases = [null, leaf, setNumeric(leaf, 17, {value: 17})];
  for (const base of bases) for (const key of [0, 1, 2, 17, 2 ** 45 + 1]) {
    for (const present of [false, true]) {
      const input = {value: key};
      const change: NumericChange<{value: number}> = present ? {key, present, value: input} : {key, present};
      const expected = present ? setNumeric(base, key, input) : deleteNumeric(base, key);
      const result = changeNumeric(base, [change]);
      input.value = -1;
      expect([...numericEntries(result)]).toEqual([...numericEntries(expected)]);
      if (expected === base) expect(result).toBe(base);
    }
  }
  const retained = findNumeric(leaf, 1)!.value;
  expect(changeNumeric(leaf, [{key: 1, present: true, value: retained}])).toBe(leaf);
});

it("matches independent point updates for mixed large radix batches", () => {
  let base: NumericTree<{value: number}> = null;
  for (let key = 0; key < 1000; key++) base = setNumeric(base, key, {value: key});
  const writes: NumericChange<{value: number}>[] = [];
  for (let key = 0; key < 5000; key++) writes.push(key % 5 === 0 ? {key, present: false} : {key, present: true, value: {value: -key}});
  writes.push({key: 2 ** 45, present: true, value: {value: 7}}, {key: 7, present: false}, {key: 7, present: true, value: {value: 77}});
  let expected = base;
  for (const change of writes) expected = change.present ? setNumeric(expected, change.key, change.value) : deleteNumeric(expected, change.key);
  const before = [...numericEntries(base)], result = changeNumeric(base, writes);
  expect([...numericEntries(base)]).toEqual(before);
  expect([...numericEntries(result)].sort(([a], [b]) => a - b)).toEqual([...numericEntries(expected)].sort(([a], [b]) => a - b));
  expect(findNumeric(result, 7)?.value.value).toBe(77);
  expect(findNumeric(result, 2 ** 45)?.value.value).toBe(7);
});
