import {expect, it} from "vitest";
import {changeNumeric, deleteNumeric, numericEntries, numericEntriesInRange, setNumeric} from "../internal/numeric-tree";

it("preserves storage order and values across sparse high-coordinate branches", () => {
  const keys = [Number.MAX_SAFE_INTEGER, 0, 1, 16, 256, 4096, 17, 255, 2 ** 48, Number.MAX_SAFE_INTEGER - 16];
  const tree = changeNumeric(null, keys.map(key => ({key, present: true as const, value: {key}})));
  const entries = [...numericEntries(tree)];
  expect(entries).toEqual([...numericEntriesInRange(tree, 0, Number.MAX_SAFE_INTEGER)]);
  expect(entries.map(([key]) => key).sort((a, b) => a - b)).toEqual([...keys].sort((a, b) => a - b));
  for (const [key, value] of entries) {expect(value).toEqual({key}); expect(Object.isFrozen(value)).toBe(true);}
  expect([...numericEntries(null)]).toEqual([]);
});

it("keeps suspended iterators on their captured tree and closes independently", () => {
  const tree = changeNumeric(null, Array.from({length: 1024}, (_, key) => ({key, present: true as const, value: key})));
  const expected = [...numericEntries(tree)], iterator = numericEntries(tree), canceled = numericEntries(tree);
  expect(iterator.next().value).toEqual(expected[0]);
  canceled.next(); canceled.return(undefined); expect(canceled.next().done).toBe(true);
  const next = setNumeric(deleteNumeric(tree, expected[1]![0]), 2 ** 48, -1);
  expect([...iterator]).toEqual(expected.slice(1));
  expect([...numericEntries(tree)]).toEqual(expected);
  expect(new Map(numericEntries(next)).has(expected[1]![0])).toBe(false);
  expect(new Map(numericEntries(next)).get(2 ** 48)).toBe(-1);
});
