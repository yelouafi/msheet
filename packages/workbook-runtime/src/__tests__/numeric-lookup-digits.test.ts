import {expect, it} from "vitest";
import {changeNumeric, findNumeric} from "../internal/numeric-tree";

it("looks up every radix boundary and sparse safe-integer coordinate without losing high digits", () => {
  const keys = new Set([0, 1, Number.MAX_SAFE_INTEGER]);
  for (let depth = 1; depth <= 13; depth++) {
    const boundary = 16 ** depth;
    for (const key of [boundary - 1, boundary, boundary + 1]) keys.add(key);
  }
  let seed = 71;
  const random = () => (seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0);
  for (let i = 0; i < 512; i++) keys.add(random() * 2 ** 21 + random() % 2 ** 21);
  const tree = changeNumeric(null, [...keys].map(key => ({key, present: true as const, value: key})));
  const removed = [...keys].filter((_, index) => index % 3 === 0);
  const retained = new Set([...keys].filter(key => !removed.includes(key)));
  const next = changeNumeric(tree, removed.map(key => ({key, present: false as const})));
  for (const key of keys) {
    expect(findNumeric(tree, key)?.value).toBe(key);
    expect(findNumeric(next, key)?.value).toBe(retained.has(key) ? key : undefined);
    if (key < Number.MAX_SAFE_INTEGER) {
      expect(findNumeric(tree, key + 1)?.value).toBe(keys.has(key + 1) ? key + 1 : undefined);
      expect(findNumeric(next, key + 1)?.value).toBe(retained.has(key + 1) ? key + 1 : undefined);
    }
  }
  for (const invalid of [-1, 0.5, NaN, Infinity, Number.MAX_SAFE_INTEGER + 1]) expect(() => findNumeric(tree, invalid)).toThrow(RangeError);
});
