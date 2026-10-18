import {planInitialLiteralProjection} from "../features/literal-projection";
import type {AuthoredCell} from "../model/workbook";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {cellCodec} from "../internal/cell-store-root";
import {expect, it} from "vitest";
import {PackedGraphCodec} from "../internal/packed-graph";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {CellEditor, readStoredCell, storedCells, storedCellsMatching} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {ownData} from "../internal/owned-data";
import {calculatedScalarFields, scalarDomainValue} from "../internal/calculated-scalar-fields";
import {packedScalarFields} from "../internal/packed-scalar-reader";
import {ErrorType} from "@msheet/core/errors";
import type {CalculatedCell} from "../model/workbook";

function finish<T>(plan: Generator<void, T>) {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it("keeps prepared scalar reads current through packed base, pending writes, deletion and revert", () => {
  const builder = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec());
  for (let row = 0; row < 70; row++) if (row !== 4) builder.add(row, 0,
    row === 1 ? {value: null} : row === 2 ? {value: {kind: "error", type: ErrorType.DIV0, message: "bad"}}
      : row === 3 ? {value: {kind: "number", value: 3}, spill: {kind: "child", anchor: {row: 0, col: 0}}}
      : {value: {kind: "number", value: row}});
  const editor = new CellEditor(finish(builder.planFinish()));
  const selected = editor.prepareFieldSelector(calculatedScalarFields,
    (payload, slot) => payload.packedGraph && packedScalarFields(payload.packedGraph, slot));
  expect(selected(0, 0)).toEqual(["number", 0]);
  expect(selected(0, 0)).toEqual(["number", 0]);
  expect(selected(1, 0)).toEqual(["scalar", null]);
  expect(selected(2, 0)).toEqual(["error", ErrorType.DIV0, "bad"]);
  expect(selected(3, 0)).toBeUndefined();
  expect(selected(4, 0)).toBeNull();
  const first = scalarDomainValue(selected(2, 0)!);
  expect(scalarDomainValue(selected(2, 0)!)).not.toBe(first);
  editor.set(0, 0, {value: {kind: "number", value: 99}});
  editor.set(4, 0, {value: "new"});
  expect(selected(0, 0)).toEqual(["number", 99]);
  expect(selected(4, 0)).toEqual(["scalar", "new"]);
  editor.delete(0, 0); editor.delete(1, 0);
  expect(selected(0, 0)).toBeNull(); expect(selected(1, 0)).toBeNull();
  editor.revert(0, 0); editor.revert(1, 0); editor.revert(4, 0);
  expect(selected(0, 0)).toEqual(["number", 0]);
  expect(selected(1, 0)).toEqual(["scalar", null]);
  expect(selected(4, 0)).toBeNull();
});

it("selects exact packed scalar shapes and preserves per-slot channel offsets", () => {
  const codec = new PackedGraphCodec<unknown>();
  const values = [
    {value: {kind: "number", value: -0}},
    {value: "text"},
    {value: {kind: "error", type: ErrorType.REF}},
    {value: {kind: "error", type: ErrorType.DIV0, message: "detail"}},
    {value: false},
    {value: null},
    {value: {kind: "number", value: NaN}},
    {value: {kind: "number", value: Infinity}},
    {value: {kind: "error", type: "not-an-error"}},
    {value: {kind: "error", type: ErrorType.REF, message: undefined}},
    {value: {kind: "error", type: ErrorType.REF, message: 1}},
    {value: {kind: "number", value: 12}, spill: {kind: "child"}},
    {value: {kind: "number", value: 13, extra: true}},
    {value: {kind: "error", type: ErrorType.REF, extra: true}},
    {value: {kind: "number", value: 14}},
  ];
  const pack = codec.pack(values.map(value => ownData(value)));
  expect(pack.starts).toBeInstanceOf(Uint32Array);
  const expected = [
    ["number", -0], ["scalar", "text"], ["error", ErrorType.REF, undefined],
    ["error", ErrorType.DIV0, "detail"], ["scalar", false], ["scalar", null],
    undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined,
    ["number", 14],
  ];
  for (let slot = 0; slot < values.length; slot++) {
    const read = Object.assign((path: readonly string[]) => codec.field(pack, slot, path),
      {hasOnly: (path: readonly string[], allowed: readonly string[], exact?: boolean) =>
        codec.hasOnlyFields(pack, slot, path, allowed, exact)});
    const actual = packedScalarFields(pack, slot);
    expect(actual).toEqual(expected[slot]);
    expect(actual).toEqual(calculatedScalarFields(read));
  }
  expect(Object.is(packedScalarFields(pack, 0)?.[1], -0)).toBe(true);
  const first = packedScalarFields(pack, 3)!;
  expect(packedScalarFields(pack, 3)).not.toBe(first);
});

it("uses the packed base selector beyond the coordinate cache while falling back for unsupported cells", () => {
  const builder = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec());
  for (let row = 0; row < 5000; row++) builder.add(row, 0, row === 17
    ? {value: {kind: "number", value: 17}, spill: {kind: "child", anchor: {row: 0, col: 0}}}
    : {value: {kind: "number", value: row}});
  const editor = new CellEditor(finish(builder.planFinish()));
  let generic = 0, direct = 0;
  const selected = editor.prepareFieldSelector(read => {generic++; return calculatedScalarFields(read);},
    (payload, slot) => {
      if (!payload.packedGraph) return undefined;
      direct++;
      return packedScalarFields(payload.packedGraph, slot);
    });
  for (let row = 0; row < 5000; row++)
    expect(selected(row, 0)).toEqual(row === 17 ? undefined : ["number", row]);
  expect(direct).toBe(5000);
  expect(generic).toBe(1);
  for (let row = 4096; row < 5000; row++)
    expect(selected(row, 0)).toEqual(["number", row]);
  expect(direct).toBe(5904);
  expect(generic).toBe(1);
  editor.set(4200, 0, {value: {kind: "number", value: 7}});
  expect(selected(4200, 0)).toEqual(["number", 7]);
  editor.delete(4200, 0);
  expect(selected(4200, 0)).toBeNull();
  editor.revert(4200, 0);
  expect(selected(4200, 0)).toEqual(["number", 4200]);
});

it("bounds prepared scalar reuse by first encountered base cells across large and overlapping ranges", () => {
  const builder = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec());
  for (let row = 0; row < 6000; row++) builder.add(row, 0, {value: {kind: "number", value: row}});
  const editor = new CellEditor(finish(builder.planFinish()));
  let classifications = 0;
  const selected = editor.prepareFieldSelector(read => {
    classifications++;
    return calculatedScalarFields(read);
  });
  const scan = (first: number, last: number) => {
    for (let row = first; row <= last; row++) expect(selected(row, 0)).toEqual(["number", row]);
  };
  scan(0, 4999); expect(classifications).toBe(5000);
  scan(0, 4999); expect(classifications).toBe(5904); // The first 4096 are retained.
  scan(2500, 5499); expect(classifications).toBe(7308); // 1596 overlap hits, 1404 misses.
  scan(5500, 5999); expect(classifications).toBe(7808);
  scan(5500, 5999); expect(classifications).toBe(8308); // Later distinct keys never displace earlier keys.

  let occupiedClassifications = 0;
  const occupied = editor.prepareFieldSelector(read => {
    occupiedClassifications++;
    return calculatedScalarFields(read);
  });
  for (let row = 0; row < 4096; row++) expect(occupied(row, 0)).toEqual(["number", row]);
  expect(occupiedClassifications).toBe(4096);
  for (let repeat = 1; repeat <= 2; repeat++) {
    for (let row = 4096; row < 4608; row++) expect(occupied(row, 0)).toEqual(["number", row]);
    expect(occupiedClassifications).toBe(4096 + repeat * 512);
  }
});

it("packs numeric channels exactly and preserves field presence, array holes and aliases", () => {
  const codec = new PackedGraphCodec<unknown>();
  const values = [-0, NaN, Infinity, -Infinity, 5, 6, 7, 8, 9];
  const pack = codec.pack(values.map(value => ownData({value})));
  expect(pack.numbers).toBeInstanceOf(Float64Array); expect(pack.starts).toBeUndefined();
  for (let index = 0; index < values.length; index++) expect((codec.read(pack, index) as {value: number}).value).toBe(values[index]);
  const shared = ownData({text: "shared", count: 7}), holes = new Array(3); holes[1] = undefined;
  const mixed = codec.pack([ownData({a: shared, b: shared, holes, explicit: undefined}), ownData({a: 1}), ownData({a: "text"})]);
  expect(mixed.starts).toBeInstanceOf(Uint32Array);
  const first = codec.read(mixed, 0) as {a: object; b: object; holes: unknown[]; explicit?: unknown};
  expect(first.a).toBe(first.b); expect(first.holes).toHaveLength(3);
  expect(Object.keys(first)).toEqual(["a", "b", "holes", "explicit"]);
  expect(Object.keys(first.a)).toEqual(["text", "count"]);
  expect(Object.keys(first.holes)).toEqual(["1"]); expect(Object.hasOwn(first, "explicit")).toBe(true);
  expect(Object.getPrototypeOf(first.holes)).toBe(Array.prototype);
  expect(Object.keys(codec.read(mixed, 1) as object)).toEqual(["a"]);
  expect(codec.read(mixed, 2)).toEqual({a: "text"});
  expect(Object.isFrozen(first)).toBe(true); expect(Object.isFrozen(first.a)).toBe(true);
});

it("retains observed identities without exposing storage or merging distinct aliased nodes", () => {
  const codec = new PackedGraphCodec<{a: {child: {x: number}}; b: {x: number}}>();
  const held = ownData({child: {x: 1}}), keys = Reflect.ownKeys(held), prototype = Object.getPrototypeOf(held);
  codec.observe({a: held, b: held.child}); codec.observe({a: held, b: held.child});
  expect(Reflect.ownKeys(held)).toEqual(keys); expect(Object.getPrototypeOf(held)).toBe(prototype);
  expect(ownData(held)).toBe(held); expect(Object.isFrozen(held)).toBe(true);
  const pack = codec.pack([ownData({a: held, b: {x: 1}})]), read = codec.read(pack, 0);
  expect(read.a).toBe(held); expect(read.b).not.toBe(held.child);
  expect(codec.read(pack, 0)).toBe(read);
  const copied = codec.pack([read]); expect(codec.read(copied, 0)).toBe(read);
});

it("builds packed blocks directly and keeps semantic no-ops and retained versions exact", () => {
  const builder = new CellStoreBuilder<{value: number; input?: string}>(new PackedCellCodec());
  for (let row = 0; row < 130; row++) builder.add(row, 1, {value: row, ...(row === 32 ? {input: "32"} : {})});
  const base = finish(builder.planFinish()), first = readStoredCell(base, 32, 1);
  if (!first.present) throw Error("Missing cell");
  expect(readStoredCell(base, 32, 1)).toEqual(first);
  const unchanged = new CellEditor(base); unchanged.set(32, 1, {value: 32, input: "32"});
  const noOp = unchanged.finish(); expect(noOp.cells).toBe(base); expect(noOp.changes).toHaveLength(0);
  const editor = new CellEditor(base); editor.set(32, 1, {value: 32}); editor.delete(63, 1); editor.set(64, 1, {value: -0});
  const result = editor.finish(); expect(result.changes).toHaveLength(3);
  expect([...storedCells(result.cells)]).toHaveLength(129);
  expect(readStoredCell(base, 32, 1)).toEqual({present: true, value: {value: 32, input: "32"}});
  expect(readStoredCell(base, 63, 1)).toEqual({present: true, value: {value: 63}});
  expect(readStoredCell(result.cells, 32, 1)).toEqual({present: true, value: {value: 32}});
  expect(readStoredCell(result.cells, 63, 1)).toEqual({present: false});
  expect(readStoredCell(result.cells, 64, 1)).toEqual({present: true, value: {value: -0}});
  expect([...storedCellsMatching(result.cells, value => Object.is(value.value, -0), new WeakMap())]).toEqual([[64, 1]]);
  const abandoned = new CellEditor(base); abandoned.set(31, 1, {value: -1}); const plan = abandoned.planFinishCells();
  plan.return(null); expect(plan.next().done).toBe(true);
  expect(readStoredCell(base, 31, 1)).toEqual({present: true, value: {value: 31}});
});

it("materializes uncached graphs without retaining decoded formula trees", () => {
  const codec = new PackedGraphCodec<{ast: {span: {start: number; end: number}}}>(false);
  const pack = codec.pack([ownData({ast: {span: {start: 0, end: 5}}})]);
  const left = codec.read(pack, 0, false), right = codec.read(pack, 0, false);
  expect(left).toEqual({ast: {span: {start: 0, end: 5}}}); expect(right).toEqual(left);
  expect(right).not.toBe(left); expect(right.ast).not.toBe(left.ast);
  expect(codec.capture(left).bridges).toBeUndefined(); expect(codec.capture(right).bridges).toBeUndefined();
});

it("lets obsolete roots and descendants collect while a repeatedly edited latest cell stays held", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module);
  const {runInNewContext} = await import(vmModule);
  const {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc");
  const collect = runInNewContext("gc") as () => void;
  const codec = new PackedGraphCodec<{content: {n: number}; format: {n: number}}>(false);
  let pack = codec.pack([ownData({content: {n: 0}, format: {n: -1}})]);
  let held = codec.read(pack, 0);
  const obsolete = [new WeakRef(held), new WeakRef(held.content), new WeakRef(held.format)];
  for (let index = 1; index <= 40; index++) {
    held = ownData(index % 2 ? {...held, content: {n: index}} : {...held, format: {n: index}});
    pack = codec.pack([held]); held = codec.read(pack, 0);
  }
  codec.close();
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(obsolete).toHaveLength(3);
  for (const reference of obsolete) expect(reference.deref()).toBeUndefined();
  expect(held).toEqual({content: {n: 39}, format: {n: 40}});
  expect(codec.read(pack, 0)).toBe(held);
});


it("preserves early exposed and finished effects while late paused reads keep their pending identity", () => {
  const editor = new CellEditor<{value: number}>(null, new PackedCellCodec());
  for (let row = 0; row < 9000; row++) editor.set(row, 0, {value: row});
  const early = editor.read(0, 0);
  const plan = editor.planFinishProjection();
  // Changes take 70 checkpoints; block sealing takes another checkpoint at
  // block 128. Read the first draft after its block has already been sealed.
  for (let step = 0; step < 71; step++) expect(plan.next().done).toBe(false);
  const late = editor.read(64, 0);
  const result = finish(plan);
  expect(editor.read(0, 0)).toBe(early); expect(editor.read(64, 0)).toBe(late);
  expect(readStoredCell(result.cells, 0, 0)).toEqual(early);
  if (!early.present) throw Error("Missing early cell");
  const canonical = readStoredCell(result.cells, 0, 0);
  if (!canonical.present) throw Error("Missing canonical cell");
  expect(canonical.value).toBe(early.value);
  expect(readStoredCell(result.cells, 64, 0)).toEqual(late);
  const publicEffects = new CellEditor<{value: number}>(null, new PackedCellCodec());
  for (let row = 0; row < 8; row++) publicEffects.set(row, 0, {value: 42 + row});
  const completed = publicEffects.finish();
  expect(completed.changes).toHaveLength(8);
  const saved = readStoredCell(completed.cells, 0, 0);
  if (!saved.present || !completed.changes[0].after.present) throw Error("Missing effect");
  expect(saved.value).toBe(completed.changes[0].after.value);
});


it("retains canonical sibling identity when converting a generic block to semantic packing", () => {
  const source = new CellEditor<{value: number}>(null);
  source.set(0, 0, {value: 1}); source.set(1, 0, {value: 2});
  for (let row = 2; row < 8; row++) source.set(row, 0, {value: row + 1});
  const generic = source.finish().cells, held = readStoredCell(generic, 1, 0);
  if (!held.present) throw Error("Missing sibling");
  const codec = new PackedCellCodec<{value: number}>(), convert = new CellEditor(generic, codec);
  convert.set(0, 0, {value: 3}); const packed = finish(convert.planFinishCells());
  const sibling = readStoredCell(packed, 1, 0);
  if (!sibling.present) throw Error("Missing packed sibling");
  expect(sibling.value).toBe(held.value); expect(cellCodec(packed)).toBe(codec);
  expect([...storedCells(packed)]).toHaveLength(8);
  const noOp = new CellEditor(packed); noOp.set(0, 0, {value: 3});
  expect(finish(noOp.planFinishCells())).toBe(packed);
  expect(readStoredCell(generic, 0, 0)).toEqual({present: true, value: {value: 1}});
  expect(readStoredCell(packed, 0, 0)).toEqual({present: true, value: {value: 3}});
});


it("preserves distinct descendants after the interner has decoded a bridged parent's child", () => {
  const codec = new PackedGraphCodec<unknown>();
  const child = codec.read(codec.pack([ownData({x: 1})]), 0);
  const parent = ownData({child}); codec.observe(parent);
  const read = codec.read(codec.pack([ownData({a: parent, b: {x: 1}})]), 0) as {a: typeof parent; b: {x: number}};
  expect(read.a).toBe(parent); expect(read.a.child).toBe(child);
  expect(read.b).toEqual({x: 1}); expect(read.b).not.toBe(child);
});

it("does not retain obsolete records through the live semantic codec's interning pool", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module);
  const {runInNewContext} = await import(vmModule);
  const {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  type Value = {content: {n: number}; format: {n: number}};
  const codec = new PackedCellCodec<Value>(), initial = new CellStoreBuilder<Value>(codec);
  initial.add(0, 0, {content: {n: 0}, format: {n: -1}});
  for (let row = 1; row < 8; row++) initial.add(row, 0, {content: {n: 100 + row}, format: {n: 200 + row}});
  let cells = finish(initial.planFinish());
  let held = (() => {const first = readStoredCell(cells, 0, 0); if (!first.present) throw Error("Missing initial cell"); return first.value;})();
  const obsolete = [new WeakRef(held), new WeakRef(held.content), new WeakRef(held.format)];
  // Release the initial presence wrapper as well as old roots before collection.
  const churn = () => {
    for (let index = 1; index <= 40; index++) {
      const edit = new CellEditor(cells);
      edit.set(0, 0, index % 2 ? {...held, content: {n: index}} : {...held, format: {n: index}});
      cells = finish(edit.planFinishCells());
      const read = readStoredCell(cells, 0, 0); if (!read.present) throw Error("Missing edited cell");
      held = read.value;
    }
  };
  churn();
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(obsolete).toHaveLength(3);
  for (const reference of obsolete) expect(reference.deref()).toBeUndefined();
  expect(held).toEqual({content: {n: 39}, format: {n: 40}});
  const current = readStoredCell(cells, 0, 0); if (!current.present) throw Error("Missing current cell");
  expect(current.value).toBe(held); expect(cellCodec(cells)).toBe(codec);
});

it("packs calculated cells on fresh formula, mixed and spill paths and on formula-only reload", async () => {
  for (const writes of [
    [{row: 0, col: 0, input: "=1+1"}],
    [{row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "=A1+1"}],
    [{row: 0, col: 0, input: "={1;2}"}],
  ]) {
    const runtime = new WorkbookRuntime({rows: 10, cols: 2}, error => {throw error;});
    try {
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
      const cells = runtime.read().state.calculation.cells["sheet-1"];
      expect(cellCodec(cells)).toBeInstanceOf(PackedCellCodec);
      expect([...storedCells(cells)].map(([row, col, cell]) => [row, col, cell.value])).toEqual(writes.length === 1 && writes[0].input === "=1+1"
        ? [[0, 0, {kind: "number", value: 2}]]
        : [[0, 0, {kind: "number", value: 1}], [1, 0, {kind: "number", value: 2}]]);
      const document = runtime.snapshot().document(), loaded = WorkbookRuntime.fromDocument(document, {}, () => {});
      expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Reload failed");
      try {
        expect(cellCodec(loaded.runtime.read().state.calculation.cells["sheet-1"])).toBeInstanceOf(PackedCellCodec);
        expect(loaded.runtime.snapshot().document()).toEqual(document);
      } finally {loaded.runtime.dispose();}
    } finally {runtime.dispose();}
  }
});


it("retains exact values and held identities across seven-to-eight-to-seven adaptive block transitions", () => {
  const builder = new CellStoreBuilder<{content: {n: number}; explicit?: undefined}>(new PackedCellCodec());
  for (let row = 0; row < 7; row++) builder.add(row, 0, {content: {n: row}, ...(row === 0 ? {explicit: undefined} : {})});
  const small = finish(builder.planFinish()), first = readStoredCell(small, 0, 0);
  if (!first.present) throw Error("Missing small cell");
  const grow = new CellEditor(small); grow.set(7, 0, {content: {n: 7}});
  const dense = finish(grow.planFinishCells()), held = readStoredCell(dense, 0, 0);
  if (!held.present) throw Error("Missing dense cell");
  expect(held.value).toBe(first.value); expect(held.value.content).toBe(first.value.content);
  const shrink = new CellEditor(dense); shrink.delete(7, 0); shrink.set(3, 0, {content: {n: 30}});
  const back = finish(shrink.planFinishCells()), restored = readStoredCell(back, 0, 0);
  if (!restored.present) throw Error("Missing restored cell");
  expect(restored.value).toBe(held.value); expect(Object.hasOwn(restored.value, "explicit")).toBe(true);
  expect([...storedCells(small)]).toHaveLength(7); expect([...storedCells(dense)]).toHaveLength(8); expect([...storedCells(back)]).toHaveLength(7);
  expect(readStoredCell(small, 3, 0)).toEqual({present: true, value: {content: {n: 3}}});
  expect(readStoredCell(back, 3, 0)).toEqual({present: true, value: {content: {n: 30}}});
  const cancel = new CellEditor(back); cancel.set(7, 0, {content: {n: 7}}); cancel.delete(7, 0);
  expect(finish(cancel.planFinishCells())).toBe(back);
  const abort = new CellEditor(back); abort.set(7, 0, {content: {n: 7}}); const plan = abort.planFinishCells();
  plan.return(null); expect(plan.next().done).toBe(true); expect([...storedCells(back)]).toHaveLength(7);
});


it("preserves present undefined and shared owned graphs across one-to-two-to-one reference blocks", () => {
  const captured = ownData({items: [1, 2]}), edit = new CellEditor<undefined | typeof captured>(null, new PackedCellCodec());
  edit.set(32, 0, undefined); const single = finish(edit.planFinishCells());
  expect(readStoredCell(single, 32, 0)).toEqual({present: true, value: undefined});
  const add = new CellEditor(single); add.set(63, 0, captured); const pair = finish(add.planFinishCells());
  const read = readStoredCell(pair, 63, 0); if (!read.present) throw Error("Missing pair");
  expect(read.value).toBe(captured);
  const remove = new CellEditor(pair); remove.delete(32, 0); const back = finish(remove.planFinishCells());
  const retained = readStoredCell(back, 63, 0); if (!retained.present) throw Error("Missing singleton");
  expect(retained.value).toBe(captured); expect([...storedCells(single)]).toEqual([[32, 0, undefined]]);
  expect([...storedCells(pair)]).toEqual([[32, 0, undefined], [63, 0, captured]]);
  expect([...storedCells(back)]).toEqual([[63, 0, captured]]);
});


it("counts tiny draft occupancy rather than offset length and compacts only on the eighth slot", () => {
  const codec = new PackedCellCodec<undefined | {n: number}>(), draft = codec.createDraft();
  draft.write(63, undefined);
  expect(draft.finish([63]).references).toEqual([undefined]);
  const transition = codec.createDraft();
  for (let index = 0; index < 7; index++) transition.write(index, ownData({n: index}));
  transition.write(3, ownData({n: 30}));
  const seven = transition.finish([0, 1, 2, 3, 4, 5, 6]);
  expect(seven.references).toHaveLength(7); expect(seven.read(3)).toEqual({n: 30});
  const crossed = codec.createDraft();
  for (let index = 0; index < 7; index++) crossed.write(index, ownData({n: index}));
  crossed.write(63, undefined); crossed.delete(63); crossed.write(63, undefined);
  const eight = crossed.finish([0, 1, 2, 3, 4, 5, 6, 63]);
  expect(eight.references).toBeUndefined(); expect(eight.read(7)).toBeUndefined(); expect(eight.read(3)).toEqual({n: 3});
  const shrink = codec.createDraft();
  for (let index = 0; index < 8; index++) shrink.write(index, ownData({n: index}));
  shrink.delete(7); const back = shrink.finish([0, 1, 2, 3, 4, 5, 6]);
  expect(back.references).toHaveLength(7); expect(back.read(6)).toEqual({n: 6});
});

it("keeps a sparse literal projection's held numeric subrecord shared across direct loading", () => {
  const builder = new CellStoreBuilder<AuthoredCell>(new PackedCellCodec());
  builder.add(63, 0, {content: {kind: "literal", input: "12", value: {kind: "number", value: 12}}});
  const cells = finish(builder.planFinish()), authored = readStoredCell(cells, 63, 0);
  if (!authored.present || authored.value.content.kind !== "literal") throw Error("Missing authored value");
  const calculated = finish(planInitialLiteralProjection(cells)), read = readStoredCell(calculated, 63, 0);
  if (!read.present) throw Error("Missing calculated value");
  expect(read.value.value).toBe(authored.value.content.value);
  expect(read.value.value).toEqual({kind: "number", value: 12});
});


it("replaces changes to alias relationships and field order while reusing identical owned graphs", () => {
  type Pair = {a: {x: number}; b: {x: number}};
  const shared = ownData({x: 1}), initial = new CellEditor<Pair>(null, new PackedCellCodec());
  initial.set(0, 0, {a: shared, b: shared});
  for (let row = 1; row < 8; row++) initial.set(row, 0, {a: {x: row}, b: {x: row}});
  const cells = finish(initial.planFinishCells());
  const distinct = new CellEditor(cells); distinct.set(0, 0, {a: {x: 1}, b: {x: 1}});
  const separated = distinct.finish(); expect(separated.changes).toHaveLength(1);
  const first = readStoredCell(separated.cells, 0, 0); if (!first.present) throw Error("Missing separated cell");
  expect(first.value.a).not.toBe(first.value.b);
  const merge = new CellEditor(separated.cells); merge.set(0, 0, {a: shared, b: shared});
  const merged = merge.finish(); expect(merged.changes).toHaveLength(1);
  const second = readStoredCell(merged.cells, 0, 0); if (!second.present) throw Error("Missing merged cell");
  expect(second.value.a).toBe(second.value.b); expect(Object.keys(second.value)).toEqual(["a", "b"]);
  const reorder = new CellEditor(merged.cells); reorder.set(0, 0, {b: shared, a: shared});
  const ordered = reorder.finish(); expect(ordered.changes).toHaveLength(1);
  const third = readStoredCell(ordered.cells, 0, 0); if (!third.present) throw Error("Missing ordered cell");
  expect(Object.keys(third.value)).toEqual(["b", "a"]); expect(third.value.a).toBe(third.value.b);
  const equalChild = ownData({x: 1}), unchanged = new CellEditor(ordered.cells);
  unchanged.set(0, 0, {b: equalChild, a: equalChild});
  const noOp = unchanged.finish(); expect(noOp.cells).toBe(ordered.cells); expect(noOp.changes).toHaveLength(0);
});

it("collects obsolete packed graphs and numeric buffers while the codec and current record remain live", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module);
  const {runInNewContext} = await import(vmModule);
  const {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const codec = new PackedGraphCodec<{value: number}>();
  let pack = codec.pack(Array.from({length: 16}, (_, value) => ownData({value})));
  codec.read(pack, 0); expect(pack.numbers).toBeInstanceOf(Float64Array);
  const obsolete = [new WeakRef(pack), new WeakRef(pack.numbers), new WeakRef((pack.numbers as Float64Array).buffer)];
  pack = codec.pack(Array.from({length: 16}, (_, index) => ownData({value: index + 100})));
  const current = codec.read(pack, 0);
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(obsolete).toHaveLength(3);
  for (const reference of obsolete) expect(reference.deref()).toBeUndefined();
  expect(current).toEqual({value: 100}); expect(codec.read(pack, 0)).toBe(current);
});
