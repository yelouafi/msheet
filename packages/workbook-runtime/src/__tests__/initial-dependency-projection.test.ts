import {InitialReadIndexBuilder} from "../internal/read-index";
import {expect, it, vi} from "vitest";
import {InitialDependencyProjection, createDependencyProjection} from "../features/initial-dependency-projection";
import {CellEditor, readStoredCell, readStoredCellFields, readUnobservedStoredCell, storedCells, unobservedStoredCells} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {PackedGraphCodec} from "../internal/packed-graph";
import type {CalculationDependencies} from "../model/calculation-dependencies";

function finish<T>(plan: Generator<void, T>): {value: T; pauses: number} {
  let step = plan.next(), pauses = 0;
  while (!step.done) {pauses++; step = plan.next();}
  return {value: step.value, pauses};
}
function trace(row: number, col: number) {
  const read = {sheet: "SHEET1", top: row, bottom: row, left: col, right: col};
  return {visibility: [], tables: [], functions: [{id: "rand", volatile: true}], occupancy: [read], values: [read], inputs: [], names: []};
}

it("matches ordinary empty-base effects in insertion order, preserving ownership, aliases and safe coordinates", () => {
  const projection = new InitialDependencyProjection(), ordinary = new CellEditor<CalculationDependencies>(null, new PackedCellCodec());
  const coordinates = [[100, 3], [31, 2], [Number.MAX_SAFE_INTEGER, 4_294_967_296], [0, 1]];
  for (const [row, col] of coordinates) {
    const input = trace(row, col); ordinary.set(row, col, input); projection.set(row, col, input);
    input.values[0].top = 999; input.functions[0].volatile = false;
  }
  ordinary.delete(10, 10); projection.delete(10, 10);
  const expected = finish(ordinary.planFinishProjection()).value, actual = finish(projection.planFinishProjection()).value;
  const effects = [...actual.changes];
  expect(effects).toHaveLength(4); expect(actual.changed).toBe(true);
  expect(effects.map(({row, col}) => [row, col])).toEqual(coordinates);
  expect(effects).toEqual([...expected.changes]);
  expect([...actual.changes]).toEqual(effects);
  expect([...storedCells(actual.cells)]).toEqual([...storedCells(expected.cells)]);
  for (const change of effects) {
    expect(Object.isFrozen(change)).toBe(true); expect(Object.isFrozen(change.before)).toBe(true); expect(Object.isFrozen(change.after)).toBe(true);
    if (!change.after.present) throw Error("Missing trace");
    expect(change.after.value.values[0]).toBe(change.after.value.occupancy[0]);
    expect(change.after.value.values[0].top).toBe(change.row); expect(change.after.value.functions[0].volatile).toBe(true);
  }
});

it("keeps nonempty bases on the ordinary editor path, including unchanged roots and exact replacement effects", () => {
  expect(createDependencyProjection(null, "owner", new InitialReadIndexBuilder({}))).toBeInstanceOf(InitialDependencyProjection);
  expect(createDependencyProjection(null)).toBeInstanceOf(CellEditor);
  const initial = new InitialDependencyProjection(); initial.set(0, 0, trace(0, 0));
  const base = finish(initial.planFinishProjection()).value.cells;
  const unchanged = createDependencyProjection(base), existing = readStoredCell(base, 0, 0);
  expect(unchanged).toBeInstanceOf(CellEditor);
  if (!existing.present) throw Error("Missing original trace");
  unchanged.set(0, 0, existing.value);
  const same = finish(unchanged.planFinishProjection()).value;
  expect(same.cells).toBe(base); expect(same.changed).toBe(false); expect([...same.changes]).toEqual([]);
  const changed = createDependencyProjection(base); changed.set(0, 0, trace(10, 20));
  const next = finish(changed.planFinishProjection()).value, effects = [...next.changes];
  expect(effects).toHaveLength(1); expect(effects[0]).toEqual({row: 0, col: 0,
    before: {present: true, value: trace(0, 0)}, after: {present: true, value: trace(10, 20)}});
  expect(readStoredCell(base, 0, 0)).toEqual({present: true, value: trace(0, 0)});
});

it.each([
  {phase: "before", method: "return"}, {phase: "during", method: "return"},
  {phase: "before", method: "throw"}, {phase: "during", method: "throw"},
])("revokes writes immediately and cancels $phase cooperative finalization with $method", ({phase, method}) => {
  const projection = new InitialDependencyProjection();
  for (let row = 0; row < 300; row++) projection.set(row, 0, trace(row, 0));
  const plan = projection.planFinishProjection();
  expect(() => projection.set(400, 0, trace(400, 0))).toThrow("closed"); expect(() => projection.delete(0, 0)).toThrow("closed");
  expect(() => projection.planFinishProjection()).toThrow("closed");
  if (phase === "during") expect(plan.next().done).toBe(false);
  if (method === "return") plan.return(undefined as never);
  else {const error = Error("stop preparation"); expect(() => plan.throw(error)).toThrow(error);}
  expect(plan.next().done).toBe(true);
});

it("rejects duplicate writes without appending extra effects and treats absent deletions as no-ops", () => {
  const projection = new InitialDependencyProjection(); projection.set(3, 4, trace(3, 4));
  expect(() => projection.set(3, 4, trace(9, 10))).toThrow("Duplicate");
  expect(() => projection.delete(3, 4)).toThrow("visited once");
  projection.delete(5, 6);
  const result = finish(projection.planFinishProjection()).value, effects = [...result.changes];
  expect(effects).toHaveLength(1); expect(effects[0].row).toBe(3); expect(effects[0].col).toBe(4);
  const empty = finish(new InitialDependencyProjection().planFinishProjection()).value;
  expect(empty.cells).toBeNull(); expect(empty.changed).toBe(false); expect([...empty.changes]).toEqual([]);
});

it("preserves the ordinary preparation checkpoints for a dense initial projection", () => {
  const projection = new InitialDependencyProjection(), ordinary = new CellEditor<CalculationDependencies>(null, new PackedCellCodec());
  for (let row = 0; row < 300; row++) {const value = trace(row, 0); projection.set(row, 0, value); ordinary.set(row, 0, value);}
  const expected = finish(ordinary.planFinishProjection()), actual = finish(projection.planFinishProjection());
  expect(actual.pauses).toBeGreaterThan(1); expect(actual.pauses).toBe(expected.pauses);
  expect([...actual.value.changes]).toHaveLength(300); expect([...actual.value.changes]).toEqual([...expected.value.changes]);
});

it("replays packed effects without populating observed graph identities and leaves ordinary reads stable", () => {
  const projection = new InitialDependencyProjection();
  for (let row = 0; row < 64; row++) projection.set(row, 0, trace(row, 0));
  const result = finish(projection.planFinishProjection()).value;
  const first = [...result.changes], second = [...result.changes];
  expect(first).toHaveLength(64); expect(second).toEqual(first);
  const a = first[31].after, b = second[31].after, ordinary = readStoredCell(result.cells, 31, 0);
  if (!a.present || !b.present || !ordinary.present) throw Error("Missing dependency trace");
  expect(a.value).not.toBe(b.value); expect(ordinary.value).not.toBe(a.value); expect(ordinary.value).not.toBe(b.value);
  expect(ordinary.value.values).not.toBe(a.value.values); expect(ordinary.value.values[0]).not.toBe(a.value.values[0]);
  expect(a.value.values[0]).toBe(a.value.occupancy[0]); expect(b.value.values[0]).toBe(b.value.occupancy[0]);
  expect(Object.isFrozen(a.value.values[0])).toBe(true);
  expect(readStoredCell(result.cells, 31, 0)).toEqual(ordinary);
  const again = readStoredCell(result.cells, 31, 0);
  if (!again.present) throw Error("Missing ordinary trace");
  expect(again.value).toBe(ordinary.value);
  expect([...result.changes]).toEqual(first);
  const afterReplay = readStoredCell(result.cells, 31, 0);
  if (!afterReplay.present) throw Error("Missing retained ordinary trace");
  expect(afterReplay.value).toBe(ordinary.value);
});

it.each([false, true])("preserves fields and aliases for unobserved reads with packed=$0", packed => {
  type RecordValue = {left: {value: number}; right: {value: number}; optional?: undefined};
  const builder = new CellStoreBuilder<RecordValue>(packed ? new PackedCellCodec() : undefined);
  for (let row = 0; row < 64; row++) {
    const shared = {value: row}; builder.add(row, 0, {left: shared, right: shared, ...(row % 2 ? {} : {optional: undefined})});
  }
  const cells = finish(builder.planFinish()).value;
  for (const row of [0, 31, 32, 63]) {
    const value = readUnobservedStoredCell(cells, row, 0), observed = readStoredCell(cells, row, 0);
    if (!value.present || !observed.present) throw Error("Missing record");
    expect(value.value).toEqual({left: {value: row}, right: {value: row}, ...(row % 2 ? {} : {optional: undefined})});
    expect(Object.hasOwn(value.value, "optional")).toBe(row % 2 === 0);
    expect(value.value.left).toBe(value.value.right); expect(Object.isFrozen(value.value.left)).toBe(true);
    if (!packed) expect(value.value).toBe(observed.value);
  }
  expect(readUnobservedStoredCell(cells, 64, 0)).toEqual({present: false});
  const small = new CellStoreBuilder<RecordValue>(new PackedCellCodec());
  const shared = {value: 7}; small.add(7, 9, {left: shared, right: shared});
  const referenceCells = finish(small.planFinish()).value;
  const unobserved = readUnobservedStoredCell(referenceCells, 7, 9), observed = readStoredCell(referenceCells, 7, 9);
  if (!unobserved.present || !observed.present) throw Error("Missing reference-backed record");
  expect(unobserved.value).toBe(observed.value); expect(unobserved.value.left).toBe(unobserved.value.right);
});

it("inspects scalar fields at mask boundaries and safe coordinates without expanding packed graphs", () => {
  const builder = new CellStoreBuilder<{nested: {value: number}; items: number[]}>(new PackedCellCodec());
  for (let row = 0; row < 128; row++) builder.add(row, 0, {nested: {value: row}, items: [row, row + 1]});
  builder.add(Number.MAX_SAFE_INTEGER, 4_294_967_296, {nested: {value: 9}, items: []});
  const cells = finish(builder.planFinish()).value;
  const read = vi.spyOn(PackedGraphCodec.prototype, "read").mockImplementation(() => {throw Error("Field inspection expanded a graph.");});
  try {
    for (const row of [0, 31, 32, 63, 64, 127]) {
      const fields = readStoredCellFields(cells, row, 0);
      expect(fields?.(["nested", "value"])).toBe(row); expect(fields?.(["items", "length"])).toBe(2);
      expect(fields?.(["items", "1"])).toBe(row + 1); expect(fields?.(["absent"])).toBeUndefined();
      expect(fields?.hasOnly(["nested"], ["value"])).toBe(true); expect(fields?.hasOnly(["nested"], [])).toBe(false);
    }
    const high = readStoredCellFields(cells, Number.MAX_SAFE_INTEGER, 4_294_967_296);
    expect(high?.(["nested", "value"])).toBe(9); expect(high?.(["items", "length"])).toBe(0);
    expect(readStoredCellFields(cells, 128, 0)).toBeUndefined(); expect(readStoredCellFields(null, 0, 0)).toBeUndefined();
    expect(() => readStoredCellFields(cells, -1, 0)).toThrow(); expect(() => readStoredCellFields(cells, 0, 0.5)).toThrow();
    expect(() => readStoredCellFields(cells, Number.MAX_SAFE_INTEGER + 1, 0)).toThrow();
  } finally {read.mockRestore();}
});

it("keeps logical traversal exact without populating packed identities", () => {
  const builder = new CellStoreBuilder<{value: number}>(new PackedCellCodec());
  for (let row = 0; row < 128; row++) builder.add(row, 0, {value: row});
  const cells = finish(builder.planFinish()).value, first = [...unobservedStoredCells(cells)], second = [...unobservedStoredCells(cells)];
  expect(first).toHaveLength(128); expect(second).toEqual(first);
  expect(first.map(([row, col, value]) => ({row, col, value: value.value}))).toEqual(
    Array.from({length: 128}, (_, row) => ({row, col: 0, value: row})));
  for (let index = 0; index < first.length; index++) expect(second[index][2]).not.toBe(first[index][2]);
  const ordinary = [...storedCells(cells)]; expect(ordinary).toEqual(first);
  expect(ordinary[31][2]).not.toBe(first[31][2]); expect([...storedCells(cells)][31][2]).toBe(ordinary[31][2]);
});
