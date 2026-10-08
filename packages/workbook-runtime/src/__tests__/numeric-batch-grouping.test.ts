import {expect, it} from "vitest";
import {changeNumeric, deleteNumeric, findNumeric, numericEntries, setNumeric, type NumericChange, type NumericTree} from "../internal/numeric-tree";

it("matches individual persistent edits across sparse batch insertions, collisions and deletions", () => {
  const keys = [0, 1, 16, 256, 4096, 65536, 2 ** 32, 2 ** 48, Number.MAX_SAFE_INTEGER];
  let actual: NumericTree<number> = null, expected: NumericTree<number> = null;
  let seed = 41;
  const random = () => (seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0);
  const entries = (tree: NumericTree<number>) => [...numericEntries(tree)].sort(([a], [b]) => a - b);
  for (let round = 0; round < 80; round++) {
    const retained = actual, before = entries(actual), writes: NumericChange<number>[] = [];
    for (let i = 0; i < 24; i++) {
      const key = keys[random() % keys.length]!;
      if (random() % 3 === 0) {writes.push({key, present: false}); expected = deleteNumeric(expected, key);}
      else {const value = random() % 17; writes.push({key, present: true, value}); expected = setNumeric(expected, key, value);}
    }
    actual = changeNumeric(actual, writes);
    expect(entries(actual)).toEqual(entries(expected));
    expect(entries(retained)).toEqual(before);
    for (const key of keys) expect(findNumeric(actual, key)?.value).toBe(findNumeric(expected, key)?.value);
    expect(changeNumeric(actual, entries(actual).map(([key, value]) => ({key, present: true, value})))).toBe(actual);
  }
});

it("collapses empty batches and retains untouched leaves when reconciling sparse writes", () => {
  expect(changeNumeric(null, [{key: 16, present: false}, {key: 256, present: false}])).toBeNull();
  const single = changeNumeric(null, [{key: 16, present: false}, {key: 256, present: true, value: 7}, {key: 4096, present: false}]);
  expect(single?.kind).toBe("leaf");
  expect(changeNumeric(single, [{key: 256, present: true, value: 7}, {key: 4096, present: false}])).toBe(single);
  const branch = changeNumeric(single, [{key: 4096, present: true, value: 8}, {key: 16, present: false}]);
  expect(findNumeric(branch, 256)).toBe(single);
  expect(changeNumeric(branch, [{key: 4096, present: false}, {key: 16, present: false}])).toBe(single);
  expect(changeNumeric(single, [{key: 256, present: false}, {key: 4096, present: true, value: 9}])).toEqual({kind: "leaf", key: 4096, value: 9});
});
