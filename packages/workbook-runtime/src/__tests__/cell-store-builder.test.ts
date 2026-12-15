import {expect, it} from "vitest";
import {storedCells} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";

it("owns sparse data and seals the builder before a yielding finalization", () => {
  const builder = new CellStoreBuilder<{input: string}>();
  const source = {input: "retained"};
  for (let index = 0; index < 300; index++) builder.add(index * 17, index % 7, source);
  source.input = "changed";
  expect(builder.has(0, 0)).toBe(true);
  expect(() => builder.add(0, 0, source)).toThrow("Duplicate");
  const plan = builder.planFinish();
  expect(() => builder.add(9999, 0, source)).toThrow("closed");
  expect(() => builder.planFinish()).toThrow("closed");
  let step = plan.next(), yields = 0;
  while (!step.done) {yields++; step = plan.next();}
  expect(yields).toBeGreaterThan(1);
  const entries = [...storedCells(step.value)];
  expect(entries).toHaveLength(300);
  for (const [row, col, data] of entries) {
    expect(col).toBe((row / 17) % 7);
    expect(data).toEqual({input: "retained"});
    expect(Object.isFrozen(data)).toBe(true);
  }
  expect(builder.has(0, 0)).toBe(false);
});

it("captures undefined payloads as present and releases drafts on canceled finalization", () => {
  const builder = new CellStoreBuilder<undefined>();
  for (let col = 0; col < 200; col++) builder.add(0, col, undefined);
  expect(builder.has(0, 0)).toBe(true);
  expect(() => builder.add(0, 0, undefined)).toThrow("Duplicate");
  const plan = builder.planFinish();
  expect(plan.next().done).toBe(false);
  plan.return(null);
  expect(builder.has(0, 0)).toBe(false);
  expect(() => builder.add(0, 0, undefined)).toThrow("closed");
});

it.each(["return", "throw"] as const)("releases an unstarted finalization on %s while keeping writes revoked", method => {
  const builder = new CellStoreBuilder<number>();
  builder.add(0, 0, 123);
  const plan = builder.planFinish();
  if (method === "return") plan.return(null);
  else expect(() => plan.throw(Error("cancel before start"))).toThrow("cancel before start");
  expect(builder.has(0, 0)).toBe(false);
  expect(plan.next().done).toBe(true);
  expect(() => builder.add(1, 0, 456)).toThrow("closed");
  expect(() => builder.planFinish()).toThrow("closed");
});
