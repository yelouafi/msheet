import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {InitialCalculatedProjection} from "../internal/initial-calculated-projection";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {CellEditor, readStoredCell, storedCells} from "../internal/cell-store";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {PackedGraphCodec} from "../internal/packed-graph";
import {ownData} from "../internal/owned-data";
import type {CalculatedCell} from "../model/workbook";

function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
const number = (value: number): CalculatedCell => ({value: {kind: "number", value}});

it("owns sparse draft writes and keeps held reads exact across overwrite, deletion and reinsertion", () => {
  const projection = new InitialCalculatedProjection(null), ordinary = new CellEditor<CalculatedCell>(null, new PackedCellCodec());
  const coordinates = [[0, 0], [31, 0], [32, 0], [63, 0], [64, 0], [127, 4], [Number.MAX_SAFE_INTEGER, 4_294_967_296]];
  for (const [row, col] of coordinates) {
    const source = {value: {kind: "number" as const, value: 7}}; projection.set(row, col, source); ordinary.set(row, col, source);
    source.value.value = 999;
  }
  const held = projection.read(31, 0);
  expect(held).toEqual({present: true, value: number(7)});
  projection.set(31, 0, number(8)); ordinary.set(31, 0, number(8));
  expect(projection.read(31, 0)).toEqual({present: true, value: number(8)});
  projection.delete(31, 0); ordinary.delete(31, 0);
  expect(projection.read(31, 0)).toEqual({present: false});
  projection.set(31, 0, {value: "replacement"}); ordinary.set(31, 0, {value: "replacement"});
  projection.delete(127, 4); ordinary.delete(127, 4);
  projection.delete(9000, 9000); ordinary.delete(9000, 9000);
  expect(held).toEqual({present: true, value: number(7)});
  if (!held.present) throw Error("Missing retained read");
  expect(Object.isFrozen(held.value)).toBe(true); expect(Object.isFrozen(held.value.value)).toBe(true);
  const actual = finish(projection.planFinishCells()), expected = finish(ordinary.planFinishCells());
  expect([...storedCells(actual)]).toHaveLength(6); expect([...storedCells(actual)]).toEqual([...storedCells(expected)]);
  expect(readStoredCell(actual, 31, 0)).toEqual({present: true, value: {value: "replacement"}});
  expect(held).toEqual({present: true, value: number(7)});
});

it("reuses an unchanged literal seed and keeps separate passes independent", () => {
  const builder = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec());
  for (let row = 0; row < 130; row++) builder.add(row, 0, number(row));
  const base = finish(builder.planFinish()), first = new InitialCalculatedProjection(base), retry = new InitialCalculatedProjection(base);
  first.set(31, 0, number(400));
  expect(retry.read(31, 0)).toEqual({present: true, value: number(31)});
  first.delete(32, 0); retry.set(31, 0, number(900));
  expect(first.read(31, 0)).toEqual({present: true, value: number(400)});
  expect(first.read(32, 0)).toEqual({present: false});
  first.set(31, 0, number(31)); first.set(32, 0, number(32));
  expect(finish(first.planFinishCells())).toBe(base);
  const changed = finish(retry.planFinishCells());
  expect(readStoredCell(changed, 31, 0)).toEqual({present: true, value: number(900)});
  expect(readStoredCell(base, 31, 0)).toEqual({present: true, value: number(31)});
  const noop = new InitialCalculatedProjection(base); noop.set(31, 0, number(31)); noop.delete(500, 0);
  expect(finish(noop.planFinishCells())).toBe(base);
});

it("packs dense results, errors and spill metadata across block boundaries", () => {
  const projection = new InitialCalculatedProjection(null), ordinary = new CellEditor<CalculatedCell>(null, new PackedCellCodec());
  for (let row = 0; row < 300; row++) {
    const value: CalculatedCell = row === 31 ? {value: {kind: "error", type: ErrorType.REF, message: "retained"}}
      : row === 63 ? {...number(4), spill: {kind: "anchor", width: 2, height: 1}}
      : number(row);
    projection.set(row, 0, value); ordinary.set(row, 0, value);
  }
  for (const row of [0, 31, 32, 63, 64, 127, 299]) expect(projection.read(row, 0)).toEqual(ordinary.read(row, 0));
  const actual = finish(projection.planFinishCells());
  expect([...storedCells(actual)]).toHaveLength(300);
  expect([...storedCells(actual)]).toEqual([...storedCells(finish(ordinary.planFinishCells()))]);
});

it.each(["return", "throw"] as const)("revokes writes and cancels unstarted or suspended finalization with %s", method => {
  for (const start of [false, true]) {
    const projection = new InitialCalculatedProjection(null);
    for (let row = 0; row < 300; row++) projection.set(row, 0, number(row));
    const held = projection.read(31, 0), plan = projection.planFinishCells();
    expect(() => projection.set(400, 0, number(4))).toThrow("closed"); expect(() => projection.delete(0, 0)).toThrow("closed");
    expect(() => projection.planFinishCells()).toThrow("closed");
    if (start) expect(plan.next().done).toBe(false);
    if (method === "return") plan.return(null); else expect(() => plan.throw(Error("cancel"))).toThrow("cancel");
    expect(plan.next().done).toBe(true); projection.discard();
    expect(held).toEqual({present: true, value: number(31)});
  }
});

it("retains only the most recent 128 decoded draft reads and releases them before sealing", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const projection = new InitialCalculatedProjection(null);
  for (let row = 0; row < 300; row++) projection.set(row, 0, number(row));
  function observe() {
    const references: WeakRef<object>[] = [];
    for (let row = 0; row < 300; row++) {
      const read = projection.read(row, 0); if (!read.present) throw Error("Missing draft read");
      references.push(new WeakRef(read.value));
    }
    return references;
  }
  const references = observe();
  for (let pass = 0; pass < 3; pass++) {await nextJob(); collect();}
  expect(references).toHaveLength(300);
  for (let row = 0; row < 172; row++) expect(references[row].deref()).toBeUndefined();
  for (let row = 172; row < 300; row++) expect(references[row].deref()).toEqual(number(row));
  const plan = projection.planFinishCells();
  for (let pass = 0; pass < 3; pass++) {await nextJob(); collect();}
  for (const reference of references) expect(reference.deref()).toBeUndefined();
  const cells = finish(plan); expect([...storedCells(cells)]).toHaveLength(300);
  expect(readStoredCell(cells, 299, 0)).toEqual({present: true, value: number(299)});
});

it("reads captured parameters, aliases, holes and field presence without populating observed graph caches", () => {
  type Graph = {a: {value: number}; b: {value: number}; items: (number | undefined)[]; optional?: undefined};
  const shared = {value: -0}, items = new Array<number | undefined>(3); items[1] = undefined; items[2] = 7;
  const graphs = new PackedGraphCodec<Graph>(), capture = graphs.capture(ownData({a: shared, b: shared, items, optional: undefined}));
  const first = graphs.readCaptured(capture), second = graphs.readCaptured(capture);
  expect(first).toEqual({a: {value: -0}, b: {value: -0}, items, optional: undefined});
  expect(first).not.toBe(second); expect(first.a).not.toBe(second.a); expect(first.a).toBe(first.b);
  expect(second.a).toBe(second.b); expect(Object.is(first.a.value, -0)).toBe(true);
  expect(Object.hasOwn(first.items, 0)).toBe(false); expect(Object.hasOwn(first.items, 1)).toBe(true);
  expect(Object.hasOwn(first, "optional")).toBe(true); expect(Object.isFrozen(first.items)).toBe(true);
  expect(capture.bridges).toBeUndefined();
});

it("writes validated scalar channels, detaches evaluator reads and restores exact literal roots", () => {
  const builder = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec());
  // A logically equal seed may have a different property order than the writer.
  for (let row = 0; row < 130; row++) if (row !== 30 && row !== 33) builder.add(row, 0, {value: {value: row, kind: "number"}});
  builder.add(30, 0, {value: {kind: "error", type: ErrorType.REF, message: undefined}});
  builder.add(33, 0, {value: "spill", spill: {kind: "anchor", height: 1, width: 2}});
  const base = finish(builder.planFinish()), projection = new InitialCalculatedProjection(base), independent = new InitialCalculatedProjection(base);
  const rows = [0, 31, 32, 63, 64, 127, 128];
  const held = projection.read(31, 0);
  for (const row of rows) {
    projection.setScalar(row, 0, ["number", 999]);
    expect(projection.readScalar(row, 0)).toEqual({kind: "number", value: 999});
    expect(independent.readScalar(row, 0)).toEqual({kind: "number", value: row});
    projection.delete(row, 0); expect(projection.readScalar(row, 0)).toBeNull();
    projection.setScalar(row, 0, ["number", row]);
  }
  const detached = projection.readScalar(32, 0);
  if (!detached || typeof detached !== "object" || !("kind" in detached) || detached.kind !== "number") throw Error("Expected numeric value");
  (detached as {value: number}).value = 1000;
  expect(projection.readScalar(32, 0)).toEqual({kind: "number", value: 32});
  expect(held).toEqual({present: true, value: number(31)});
  projection.setScalar(30, 0, ["error", ErrorType.REF, undefined]);
  projection.set(30, 0, {value: {kind: "error", type: ErrorType.REF, message: undefined}});
  projection.setScalar(33, 0, ["scalar", "spill"]);
  projection.set(33, 0, {value: "spill", spill: {kind: "anchor", height: 1, width: 2}});
  expect(finish(projection.planFinishCells())).toBe(base);
  independent.discard(); expect(() => independent.readScalar(0, 0)).toThrow("closed");
  expect(() => projection.setScalar(0, 0, ["number", 3])).toThrow("closed");
});

it("preserves scalar kinds and error messages alongside generic spills and undefined fields", () => {
  const projection = new InitialCalculatedProjection(null);
  const entries = [null, false, true, "", "text", {kind: "number" as const, value: 3},
    ...Object.values(ErrorType).flatMap(type => [{kind: "error" as const, type}, {kind: "error" as const, type, message: ""}, {kind: "error" as const, type, message: "detail"}])];
  for (const [row, value] of entries.entries()) {
    const fields = value && typeof value === "object" ? value.kind === "number" ? ["number", value.value] as const
      : ["error", value.type, "message" in value ? value.message : undefined] as const : ["scalar", value] as const;
    projection.setScalar(row, 0, fields);
    expect(projection.read(row, 0)).toEqual({present: true, value: {value}});
    const domain = projection.readScalar(row, 0);
    if (value && typeof value === "object" && value.kind === "error") expect(domain).toMatchObject({type: value.type, message: "message" in value ? value.message : undefined});
    else expect(domain).toEqual(value);
  }
  projection.set(127, 0, {value: {kind: "error", type: ErrorType.REF, message: undefined}});
  projection.set(128, 0, {value: "spill", spill: {kind: "anchor", height: 1, width: 2}});
  expect(projection.readScalar(128, 0)).toBe("spill");
  const sealed = finish(projection.planFinishCells());
  expect([...storedCells(sealed)]).toHaveLength(entries.length + 2);
  expect(readStoredCell(sealed, 127, 0)).toEqual({present: true, value: {value: {kind: "error", type: ErrorType.REF, message: undefined}}});
  expect(readStoredCell(sealed, 128, 0)).toEqual({present: true, value: {value: "spill", spill: {kind: "anchor", height: 1, width: 2}}});
});
