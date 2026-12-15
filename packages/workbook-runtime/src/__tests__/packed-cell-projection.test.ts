import {expect, it, vi} from "vitest";
import {PackedGraphCodec} from "../internal/packed-graph";
import {ownData} from "../internal/owned-data";
import {CellEditor, readStoredCell, type CellStore} from "../internal/cell-store";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {planInitialLiteralProjection} from "../features/literal-projection";
import type {AuthoredCell} from "../model/workbook";

function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it("copies exact selected subgraphs, channel offsets and aliases into an independent record", () => {
  const codec = new PackedGraphCodec<unknown>(), holes = new Array(4); holes[1] = undefined; holes[3] = -0;
  const shared = ownData({items: holes, text: "\n", no: false, nil: null});
  const values = [ownData({content: {value: shared}, alias: shared, unrelated: {number: 100}}),
    ownData({unrelated: "other", content: {value: {items: [NaN, Infinity], text: "last", missing: undefined}}, alias: {other: 4}})];
  const pack = codec.pack(values), fields = ownData([{key: "value", path: ["content", "value"]}, {key: "alias", path: ["alias"]}, {key: "absent", path: ["missing"]}]);
  const held = codec.read(pack, 0) as typeof values[0], captures = values.map((_, slot) => codec.project(pack, slot, fields));
  const projected = codec.packCaptured(captures);
  for (let slot = 0; slot < values.length; slot++) expect(codec.read(projected, slot)).toEqual({value: values[slot].content.value, alias: values[slot].alias, absent: undefined});
  const read = codec.read(projected, 0) as {value: unknown; alias: unknown};
  expect(read.value).toBe(held.content.value); expect(read.alias).toBe(read.value);
  expect(Object.keys(read)).toEqual(["value", "alias", "absent"]);
  expect(projected.numbers).not.toBe(pack.numbers);
  expect(() => codec.project(pack, 0, [{key: "x", path: []}, {key: "x", path: []}])).toThrow("Duplicate");
});

it("projects packed literals without graph reads and preserves reference fallbacks, held values and old stores", () => {
  const editor = new CellEditor<AuthoredCell>(null, new PackedCellCodec());
  for (let row = 0; row < 65; row++) editor.set(row, 0, {content: {kind: "literal", input: String(row), value: {kind: "number", value: row}}});
  const cells = finish(editor.planFinishCells()), authored = readStoredCell(cells, 31, 0);
  if (!authored.present || authored.value.content.kind !== "literal") throw Error("Missing authored literal");
  const reads = vi.spyOn(PackedGraphCodec.prototype, "read");
  let projected;
  try {projected = finish(planInitialLiteralProjection(cells)); expect(reads).not.toHaveBeenCalled();} finally {reads.mockRestore();}
  const held = readStoredCell(projected, 31, 0); if (!held.present) throw Error("Missing projected cell");
  expect(held.value.value).toBe(authored.value.content.value);
  expect(readStoredCell(projected, 64, 0)).toEqual({present: true, value: {value: {kind: "number", value: 64}}});
  const edit = new CellEditor(cells); edit.set(31, 0, {content: {kind: "literal", input: "new", value: "new"}}); finish(edit.planFinishCells());
  expect(readStoredCell(projected, 31, 0)).toEqual(held); expect(readStoredCell(cells, 31, 0)).toEqual(authored);
});

it("preserves nonliteral errors and cooperatively cancels a large projection", () => {
  const editor = new CellEditor<AuthoredCell>(null, new PackedCellCodec());
  for (let row = 0; row < 256; row++) editor.set(row, 0, {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}});
  const cells = finish(editor.planFinishCells()), canceled = planInitialLiteralProjection(cells);
  expect(canceled.next().done).toBe(false); canceled.return(null); expect(canceled.next().done).toBe(true);
  const invalid = new CellEditor(cells); invalid.set(2, 0, {content: {kind: "formula", formula: "=1"}});
  expect(() => finish(planInitialLiteralProjection(finish(invalid.planFinishCells())))).toThrow("requires literal");
  expect(readStoredCell(cells, 2, 0).present).toBe(true);
});

it("collects source packs and buffers while a projected pack remains live", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const codec = new PackedGraphCodec<unknown>(), fields = ownData([{key: "value", path: ["content", "value"]}]);
  let pack = codec.pack(Array.from({length: 16}, (_, value) => ownData({content: {value: {kind: "number", value}}, input: String(value)})));
  const references = [new WeakRef(pack), new WeakRef(pack.numbers), new WeakRef((pack.numbers as Float64Array).buffer)];
  const projected = codec.packCaptured(Array.from({length: 16}, (_, slot) => codec.project(pack, slot, fields)));
  pack = codec.pack([ownData({value: "replacement"})]);
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  for (const reference of references) expect(reference.deref()).toBeUndefined();
  expect(codec.read(projected, 15)).toEqual({value: {kind: "number", value: 15}}); expect(codec.read(pack, 0)).toEqual({value: "replacement"});
});

it("does not retain source blocks through the live projected payload closure", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const references: WeakRef<object>[] = [], original = PackedGraphCodec.prototype.packCaptured;
  const packs = vi.spyOn(PackedGraphCodec.prototype, "packCaptured").mockImplementation(function (this: PackedGraphCodec<unknown>, captures) {
    const pack = original.call(this, captures); references.push(new WeakRef(pack), new WeakRef(pack.numbers));
    if (pack.numbers instanceof Float64Array) references.push(new WeakRef(pack.numbers.buffer));
    return pack;
  });
  let cells: CellStore<AuthoredCell> = null;
  try {
    const editor = new CellEditor<AuthoredCell>(null, new PackedCellCodec());
    for (let row = 0; row < 16; row++) editor.set(row, 0, {content: {kind: "literal", input: String(row), value: {kind: "number", value: row}}});
    cells = finish(editor.planFinishCells());
  } finally {packs.mockRestore();}
  expect(references).toHaveLength(3);
  const root = new WeakRef(cells!), projected = finish(planInitialLiteralProjection(cells!)); cells = null;
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(root.deref()).toBeUndefined(); for (const reference of references) expect(reference.deref()).toBeUndefined();
  expect(readStoredCell(projected, 15, 0)).toEqual({present: true, value: {value: {kind: "number", value: 15}}});
});
