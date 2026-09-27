import {expect, it} from "vitest";
import {changeNumeric, numericEntriesInRange, setNumeric, type NumericTree} from "../internal/numeric-tree";

// Independent reference traversal retains the original recursive pruning and
// callback semantics, including visits to nonempty branches that get pruned.
function* reference(tree: NumericTree<number>, minimum: number, maximum: number, visit: () => void,
  prefix = 0, stride = 1): Generator<readonly [number, number]> {
  if (!tree || minimum > maximum) return;
  visit();
  const first = prefix >= minimum ? prefix : prefix + Math.ceil((minimum - prefix) / stride) * stride;
  if (first > maximum) return;
  if (tree.kind === "leaf") {if (tree.key >= minimum && tree.key <= maximum) yield [tree.key, tree.value]; return;}
  for (let slot = 0; slot < tree.children.length; slot++)
    yield* reference(tree.children[slot] ?? null, minimum, maximum, visit, prefix + slot * stride, stride * 16);
}

it("preserves range results, storage order and exact budget visits across sparse high coordinates", () => {
  const keys = [...Array.from({length: 800}, (_, i) => (i * 7919) % 12007),
    2 ** 32, 2 ** 48, Number.MAX_SAFE_INTEGER - 16, Number.MAX_SAFE_INTEGER];
  const tree = changeNumeric(null, keys.map(key => ({key, present: true as const, value: key})));
  for (const [minimum, maximum] of [[0, Number.MAX_SAFE_INTEGER], [0, 0], [4, 3], [16, 256], [500, 5000],
    [12000, 12006], [2 ** 32 - 1, 2 ** 32 + 1], [2 ** 48, Number.MAX_SAFE_INTEGER - 1],
    [Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER]]) {
    let expectedVisits = 0, actualVisits = 0;
    const expected = [...reference(tree, minimum, maximum, () => expectedVisits++)];
    const actual = [...numericEntriesInRange(tree, minimum, maximum, () => actualVisits++)];
    expect(actual).toEqual(expected); expect(actualVisits).toBe(expectedVisits);
    expect(actual.map(([key]) => key).sort((a,b) => a-b)).toEqual([...new Set(keys)].filter(key => key >= minimum && key <= maximum).sort((a,b) => a-b));
  }
  expect([...numericEntriesInRange(null, 0, 100, () => {throw Error("unexpected visit");})]).toEqual([]);
  expect(() => [...numericEntriesInRange(tree, -1, 10)]).toThrow(RangeError);
});

it("keeps suspended traversals isolated and propagates cancellation and budget failures", () => {
  const tree = changeNumeric(null, Array.from({length: 100}, (_, key) => ({key, present: true as const, value: key})));
  const expected = [...reference(tree, 3, 80, () => {})];
  let visits = 0;
  const suspended = numericEntriesInRange(tree, 3, 80), canceled = numericEntriesInRange(tree, 3, 80, () => visits++);
  expect(suspended.next().value).toEqual(expected[0]); canceled.next();
  canceled.return(undefined); const stoppedAt = visits;
  expect(canceled.next().done).toBe(true); expect(visits).toBe(stoppedAt);
  setNumeric(tree, 16, -1);
  expect([...suspended]).toEqual(expected.slice(1));
  let used = 0;
  const limited = numericEntriesInRange(tree, 3, 80, () => {if (++used === 7) throw Error("budget");});
  expect(() => [...limited]).toThrow("budget"); expect(used).toBe(7);
  expect(limited.next().done).toBe(true);
  expect([...numericEntriesInRange(tree, 3, 80)]).toEqual(expected);
});
