import {expect, it} from "vitest";
import {numericEntries, planChangeNumeric, setNumeric, type NumericChange, type NumericTree} from "../internal/numeric-tree";

function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it.each([1, 64, 4096])("bounds cooperative directory work across capture, reconciliation and grouping at stride %i", stride => {
  const count = 2048, base = setNumeric<number>(null, 0, 7);
  const changes: NumericChange<number>[] = Array.from({length: count}, (_, index) => ({key: index * stride + 1, present: true, value: index}));
  changes.push({key: Number.MAX_SAFE_INTEGER, present: true, value: 99}, {key: 2 ** 32, present: true, value: 42});
  let oracle: NumericTree<number> = base;
  for (const change of changes) if (change.present) oracle = setNumeric(oracle, change.key, change.value);
  let work = 0, yields = 0;
  const plan = planChangeNumeric(base, changes, () => work++);
  let previous = 0, step = plan.next();
  while (!step.done) {
    expect(work - previous).toBeLessThanOrEqual(128);
    expect([...numericEntries(base)]).toEqual([[0, 7]]);
    previous = work; yields++; step = plan.next();
  }
  expect(work - previous).toBeLessThanOrEqual(128);
  expect(yields).toBeGreaterThan(32); // assembly also pauses after input capture.
  const entries = [...numericEntries(step.value)];
  expect(entries).toHaveLength(count + 3);
  expect(entries).toEqual([...numericEntries(oracle)]);
  expect(entries).toContainEqual([Number.MAX_SAFE_INTEGER, 99]);
  expect(entries).toContainEqual([2 ** 32, 42]);
});

it("can cancel and fail during directory assembly without changing the retained source", () => {
  const base = setNumeric<number>(null, 0, 7), count = 2048;
  const changes: NumericChange<number>[] = Array.from({length: count}, (_, index) => ({key: index * 64 + 63, present: true, value: index}));
  let work = 0;
  const plan = planChangeNumeric(base, changes, () => work++);
  let step = plan.next();
  while (!step.done && work < count + 256) step = plan.next();
  expect(step.done).toBe(false);
  expect(work).toBeGreaterThan(count);
  plan.return(null);
  expect(plan.next().done).toBe(true);
  expect([...numericEntries(base)]).toEqual([[0, 7]]);
  work = 0;
  const failed = planChangeNumeric(base, changes, () => {if (++work === count + 256) throw Error("assembly failed");});
  expect(() => finish(failed)).toThrow("assembly failed");
  expect(failed.next().done).toBe(true);
  expect([...numericEntries(base)]).toEqual([[0, 7]]);
  expect(finish(planChangeNumeric(base, [{key: 0, present: true, value: 7}, {key: 1, present: false}]))).toBe(base);
});
