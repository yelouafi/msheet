import {cancelsAtFormulaRoot} from "@msheet/formula/near-zero";
import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {numberBackend} from "@msheet/core/numeric";
import {expect, it} from "vitest";
import {parse} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {collectFormulaDependencies} from "../features/formula-order";
import type {FormulaProgram} from "../model/formula-program";
import {StoredProgramCodec, materializeStoredProgram, readStoredProgramReferences, createProgramMaterializer} from "../internal/stored-formula-program";
import {isStoredProgramRoot, storedProgramPacket} from "../internal/stored-program-root";
import {PackedGraphCodec, type GraphCapture, type PackedGraph} from "../internal/packed-graph";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {equalData} from "../internal/equal-data";
import {detachData} from "../internal/detach-data";
import {ownData} from "../internal/owned-data";

function compile(expression: string): FormulaProgram {
  const ast = parse(tokenize(expression)); return {kind: "compiled", ast, cancelsAtRoot: cancelsAtFormulaRoot(ast), ...collectFormulaDependencies(ast)};
}
function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it("shares one exact formula template across separated islands with mixed reference anchors", () => {
  const codec = new StoredProgramCodec(), builder = new CellStoreBuilder(codec), templates = new Set<object>();
  const islands = [{row: 0, col: 4, relative: "A", fixedRow: "C"},
    {row: 1024, col: 8, relative: "E", fixedRow: "G"}, {row: 2048, col: 12, relative: "I", fixedRow: "K"}];
  for (const island of islands) for (let offset = 0; offset < 64; offset++) {
    const row = island.row + offset, program = codec.capture(compile(`${island.relative}${row + 1}+$B$1+${island.fixedRow}$2+$D${row + 3}`));
    templates.add((storedProgramPacket(program) as {capture: GraphCapture<FormulaProgram>}).capture.template);
    builder.add(row, island.col, program);
  }
  expect(templates.size).toBe(1);
  const cells = finish(builder.planFinish()); codec.close();
  for (const island of islands) for (const offset of [0, 31, 32, 63]) {
    const row = island.row + offset, stored = readStoredCell(cells, row, island.col);
    if (!stored.present) throw Error("Missing island formula");
    const graph = (storedProgramPacket(stored.value) as {block: {graph: PackedGraph<FormulaProgram>}}).block.graph;
    expect(graph.templates).toBe([...templates][0]);
    expect(materializeStoredProgram(stored.value)).toEqual(compile(`${island.relative}${row + 1}+$B$1+${island.fixedRow}$2+$D${row + 3}`));
  }
});

it("stores exact parsed spans, literal spellings, mixed reference flags and qualified bindings", () => {
  const expressions = ['01.00+Sheet1!$A1+A$2+$A$3', 'SUM(A1:A3)+Book!Rate', 'Sales[[#Headers],[Amount]]', '{1.00,"text";TRUE,#REF!}'];
  const codec = new StoredProgramCodec(), logical = expressions.map(compile);
  const roots = logical.map(program => codec.capture(program)), block = codec.pack(roots);
  expect(roots).toHaveLength(4);
  for (let slot = 0; slot < roots.length; slot++) {
    expect(isStoredProgramRoot(roots[slot])).toBe(true);
    expect(Object.keys(roots[slot])).toEqual(["kind"]);
    expect(ownData(roots[slot])).toBe(roots[slot]);
    expect(Object.isFrozen(roots[slot])).toBe(true);
    expect(block.read(slot)).toBe(roots[slot]);
    expect(materializeStoredProgram(roots[slot])).toEqual(logical[slot]);
  }
  const first = materializeStoredProgram(roots[0]);
  if (first.kind !== "compiled" || first.ast.type !== "binaryOp") throw Error("Missing parsed arithmetic program");
  expect(first.references).toEqual([
    {sheet: null, top: 2, bottom: 2, left: 0, right: 0},
    {sheet: null, top: 1, bottom: 1, left: 0, right: 0},
    {sheet: "Sheet1", top: 0, bottom: 0, left: 0, right: 0},
  ]);
});

it("reads exact ordering references without an AST, even when the packed root is observed", () => {
  const logical = compile("SUM(Sales[Amount])+Book!Rate+A1"), codec = new StoredProgramCodec();
  const root = codec.capture(logical); codec.pack([root]); codec.close();
  const references = readStoredProgramReferences(root);
  if (logical.kind !== "compiled") throw Error("Missing logical program");
  expect(references).toEqual({kind: "compiled", references: logical.references, names: logical.names, structuredReferences: logical.structuredReferences});
  expect(Object.hasOwn(references, "ast")).toBe(false);
  expect(readStoredProgramReferences(codec.capture({kind: "invalid", message: "invalid"}))).toEqual({kind: "invalid"});
  const graphs = new PackedGraphCodec<unknown>(), shared = ownData({x: 1}), holes = new Array(3); holes[1] = undefined;
  const owned = ownData({ast: {literal: "hidden"}, a: shared, b: shared, holes, explicit: undefined});
  graphs.observe(owned); const pack = graphs.pack([owned]);
  const selected = graphs.selectFields(pack, 0, ["a", "b", "holes", "explicit", "absent"]);
  expect(Object.keys(selected)).toEqual(["a", "b", "holes", "explicit"]); expect(Object.hasOwn(selected, "ast")).toBe(false);
  expect(selected.a).toBe(shared); expect(selected.b).toBe(shared); expect(selected).not.toBe(owned);
  expect((selected.holes as unknown[]).length).toBe(3); expect(Object.keys(selected.holes as object)).toEqual(["1"]);
  expect(Object.hasOwn(selected, "explicit")).toBe(true); expect(Object.hasOwn(selected, "absent")).toBe(false);
  expect(Object.isFrozen(selected)).toBe(true);
});

it("copies extraction parameters so an obsolete numeric backing buffer can collect", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const codec = new PackedGraphCodec<{a: number; b: number}>(false);
  let pack = codec.pack(Array.from({length: 16}, (_, index) => ownData({a: index, b: index * 2})));
  const capture = codec.extract(pack, 3);
  expect(pack.numbers).toBeInstanceOf(Float64Array);
  const obsolete = new WeakRef((pack.numbers as Float64Array).buffer);
  pack = codec.pack([ownData({a: 100, b: 200})]);
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(obsolete.deref()).toBeUndefined(); expect(capture.numbers).toEqual([3, 6]);
  expect(codec.read(codec.packCaptured([capture]), 0, false)).toEqual({a: 3, b: 6});
  expect(codec.read(pack, 0, false)).toEqual({a: 100, b: 200});
});

it("does not retain obsolete program blocks through newly published handles", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const codec = new StoredProgramCodec(), builder = new CellStoreBuilder(codec);
  for (let row = 0; row < 64; row++) builder.add(row, 0, codec.capture(compile(`A${row + 1}+1`)));
  let cells = finish(builder.planFinish()); codec.close();
  const obsolete = (() => {
    const first = readStoredCell(cells, 0, 0); if (!first.present) throw Error("Missing first program");
    const state = storedProgramPacket(first.value) as {block: {graph: {numbers: Float64Array}}};
    return [new WeakRef(first.value), new WeakRef(state.block), new WeakRef(state.block.graph.numbers.buffer)];
  })();
  const replace = () => {
    for (let row = 0; row < 64; row++) {
      const edit = new CellEditor(cells); edit.set(row, 0, codec.capture(compile(`A${row + 1}+2`)));
      cells = finish(edit.planFinishCells()); codec.close();
    }
  };
  replace();
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(obsolete).toHaveLength(3); for (const reference of obsolete) expect(reference.deref()).toBeUndefined();
  const current = readStoredCell(cells, 0, 0); if (!current.present) throw Error("Missing current program");
  expect(materializeStoredProgram(current.value)).toEqual(compile("A1+2"));
});

it("does not link a held old program to a later unpublished block", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const codec = new StoredProgramCodec(), held = codec.capture(compile("A1+1")), original = codec.pack([held]);
  const obsolete = (() => {
    const next = codec.pack([held, codec.capture(compile("A2+2"))]);
    const other = next.read(1), state = storedProgramPacket(other) as {block: object};
    return new WeakRef(state.block);
  })();
  codec.close();
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(obsolete.deref()).toBeUndefined(); expect(original.read(0)).toBe(held);
  expect(materializeStoredProgram(held)).toEqual(compile("A1+1"));
});

it("extracts captured graph channels without retaining or decoding a packed slot", () => {
  const codec = new PackedGraphCodec<unknown>(false), shared = ownData({x: -0}); codec.observe(shared);
  const values = [ownData({a: shared, b: shared, source: "1.00"}), ownData({nested: [NaN, Infinity, -Infinity]})];
  const pack = codec.pack(values), copies = values.map((_, slot) => codec.extract(pack, slot));
  const cloned = codec.packCaptured(copies);
  expect(copies).toHaveLength(2);
  for (let slot = 0; slot < values.length; slot++) expect(codec.read(cloned, slot, false)).toEqual(values[slot]);
  const first = codec.read(cloned, 0, false) as {a: object; b: object};
  expect(first.a).toBe(shared); expect(first.b).toBe(shared);
  expect(copies[0].numbers).toEqual([-0]);
});

it("keeps opaque token equality and detachment distinct from logical materialization", () => {
  const codec = new StoredProgramCodec(), first = codec.capture(compile("A1+2")), same = codec.capture(compile("A1+2"));
  expect(equalData(first, first)).toBe(true); expect(equalData(first, same)).toBe(false);
  expect(equalData(first, {kind: "compiled"})).toBe(false);
  expect(equalData({program: first}, {program: same})).toBe(false);
  expect(detachData(ownData({program: first})).program).toBe(first);
  expect(materializeStoredProgram(first)).toEqual(materializeStoredProgram(same));
});

it("transfers duplicate draft handles once and preserves held handles through block replacement", () => {
  const codec = new StoredProgramCodec(), first = codec.capture(compile("A1+2"));
  const builder = new CellStoreBuilder(codec);
  builder.add(0, 0, first); builder.add(1, 0, first);
  for (let row = 2; row < 65; row++) builder.add(row, 0, codec.capture(compile(`A${row + 1}+2`)));
  const base = finish(builder.planFinish()), held = readStoredCell(base, 1, 0);
  if (!held.present) throw Error("Missing held program");
  expect(held.value).toBe(first);
  const edit = new CellEditor(base); edit.set(31, 0, codec.capture({kind: "invalid", message: "exact invalid expression"}));
  const next = finish(edit.planFinishCells()), retained = readStoredCell(next, 1, 0);
  if (!retained.present) throw Error("Missing retained program");
  expect(retained.value).toBe(first);
  expect(materializeStoredProgram(first)).toEqual(compile("A1+2"));
  const changed = readStoredCell(next, 31, 0), previous = readStoredCell(base, 31, 0);
  if (!changed.present || !previous.present) throw Error("Missing changed program");
  expect(materializeStoredProgram(changed.value)).toEqual({kind: "invalid", message: "exact invalid expression"});
  expect(materializeStoredProgram(previous.value)).toEqual(compile("A32+2"));
  const unchanged = new CellEditor(next); unchanged.set(1, 0, first);
  expect(finish(unchanged.planFinishCells())).toBe(next);
});

it("bounds preparation materialization at 128 programs and gives mutable consumers fresh trees", () => {
  const codec = new StoredProgramCodec(), roots = Array.from({length: 130}, (_, row) => codec.capture(compile(`A${row + 1}+01.00`)));
  codec.pack(roots.slice(0, 64)); codec.pack(roots.slice(64, 128)); codec.pack(roots.slice(128));
  const materializer = createProgramMaterializer(), first = materializer.read(roots[0]);
  expect(materializer.read(roots[0])).toBe(first);
  for (let index = 1; index < 130; index++) materializer.read(roots[index]);
  const evicted = materializer.read(roots[0]); expect(evicted).toEqual(first); expect(evicted).not.toBe(first);
  expect(new PackedGraphCodec<FormulaProgram>(false).capture(evicted).bridges).toBeUndefined();
  const mutable = detachData(evicted);
  if (mutable.kind !== "compiled" || mutable.ast.type !== "binaryOp" || mutable.ast.right.type !== "number") throw Error("Missing numeric literal");
  expect(mutable.ast.right.literal).toBe("01.00"); mutable.ast.right.literal = "999";
  const restored = materializeStoredProgram(roots[0]); expect(restored).toEqual(first);
  materializer.clear(); expect(materializer.read(roots[0])).not.toBe(evicted); materializer.clear();
});

it("keeps closed codecs readable and repacks duplicate handles across blocks without rebinding them", () => {
  const codec = new StoredProgramCodec(), first = codec.capture(compile("A1+01.00"));
  const block = codec.pack([first]); codec.close();
  const next = codec.pack([first, first]);
  expect(block.read(0)).toBe(first); expect(next.read(0)).toBe(first); expect(next.read(1)).toBe(first);
  expect(materializeStoredProgram(first)).toEqual(compile("A1+01.00"));
  const nextCodec = new StoredProgramCodec(), other = nextCodec.capture(compile("$A$1+2"));
  const copied = nextCodec.pack([first, other]); nextCodec.close();
  expect(copied.read(0)).toBe(first); expect(materializeStoredProgram(copied.read(1))).toEqual(compile("$A$1+2"));
});

it("releases expanded ASTs after clearing the preparation cache while compact programs remain live", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const codec = new StoredProgramCodec(), root = codec.capture(compile("A1+01.00")); codec.pack([root]); codec.close();
  const cache = createProgramMaterializer();
  const obsolete = (() => {
    const program = cache.read(root); if (program.kind !== "compiled") throw Error("Missing compiled program");
    return [new WeakRef(program), new WeakRef(program.ast)];
  })();
  cache.clear();
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(obsolete).toHaveLength(2); for (const reference of obsolete) expect(reference.deref()).toBeUndefined();
  expect(cache.read(root)).toEqual(compile("A1+01.00")); cache.clear();
});

it("evicts exactly one oldest program at the 129th materialization", () => {
  const codec = new StoredProgramCodec(), roots = Array.from({length: 129}, (_, index) => codec.capture(compile(`A${index + 1}+1`)));
  const cache = createProgramMaterializer(), held = roots.slice(0, 128).map(root => cache.read(root));
  expect(held).toHaveLength(128);
  const latest = cache.read(roots[128]);
  for (let index = 1; index < 128; index++) expect(cache.read(roots[index])).toBe(held[index]);
  expect(cache.read(roots[128])).toBe(latest);
  const evicted = cache.read(roots[0]); expect(evicted).toEqual(held[0]); expect(evicted).not.toBe(held[0]); cache.clear();
});

it("refreshes a cache hit before evicting the least recently used program", () => {
  const codec = new StoredProgramCodec(), roots = Array.from({length: 129}, (_, index) => codec.capture(compile(`A${index + 1}+1`)));
  const cache = createProgramMaterializer(), held = roots.slice(0, 128).map(root => cache.read(root));
  expect(held).toHaveLength(128); expect(cache.read(roots[0])).toBe(held[0]);
  cache.read(roots[128]); expect(cache.read(roots[0])).toBe(held[0]);
  const evicted = cache.read(roots[1]); expect(evicted).toEqual(held[1]); expect(evicted).not.toBe(held[1]); cache.clear();
});

it("reads direct ordering channels by their exact paths across mixed sealed slots and preserves observed identities", async () => {
  const {readStoredDirectReferencesAt} = await import("../internal/stored-formula-program");
  const codec = new StoredProgramCodec(), builder = codec.createInitialBuilder();
  for (const row of [0, 31, 32, 63, 64, 128]) builder.set(row, 2, compile("A1+$A$1+A2:A4+Other!$B$2+Missing!C3"));
  builder.set(33, 2, compile("Sales[Amount]+Rate+A1"));
  builder.set(65, 2, {kind: "invalid", message: "exact invalid message"});
  const cells = finish(builder.planFinish()); codec.close();
  const observed = readStoredCell(cells, 31, 2);
  if (!observed.present) throw Error("Missing observed program");
  for (const row of [0, 31, 32, 63, 64, 128]) {
    const references = readStoredDirectReferencesAt(cells, row, 2);
    if (!references) throw Error("Missing direct cursor");
    expect(references.length).toBe(4);
    expect(Array.from({length: references.length}, (_, index) => ({...references.at(index)!}))).toEqual([
      {sheet: "Missing", top: 2, bottom: 2, left: 2, right: 2},
      {sheet: "Other", top: 1, bottom: 1, left: 1, right: 1},
      {sheet: null, top: 1, bottom: 3, left: 0, right: 0},
      {sheet: null, top: 0, bottom: 0, left: 0, right: 0},
    ]);
  }
  expect(readStoredDirectReferencesAt(cells, 33, 2)).toBeUndefined();
  expect(readStoredDirectReferencesAt(cells, 65, 2)?.length).toBe(0);
  expect(readStoredDirectReferencesAt(cells, 66, 2)).toBeUndefined();
  const reread = readStoredCell(cells, 31, 2);
  expect(reread.present && reread.value).toBe(observed.value);
  expect(materializeStoredProgram(observed.value)).toEqual(compile("A1+$A$1+A2:A4+Other!$B$2+Missing!C3"));
});

it("uses distinct ranked slots for direct references and scalar evaluation in sparse blocks across row bands", async () => {
  const {readStoredDirectReferencesAt, evaluateStoredScalarAt} = await import("../internal/stored-formula-program");
  const codec = new StoredProgramCodec(), builder = codec.createInitialBuilder();
  const rows = [0, 31, 32, 63, 64, 95, 96, 127, 128, 193];
  for (const row of rows) builder.set(row, 2, compile(`A${row + 2}+${row + 11}`));
  const cells = finish(builder.planFinish()); codec.close();
  for (const row of rows) {
    const cursor = readStoredDirectReferencesAt(cells, row, 2);
    if (!cursor) throw Error("Missing direct cursor");
    expect(cursor.length).toBe(1);
    expect({...cursor.at(0)!}).toEqual({sheet: null, top: row + 1, bottom: row + 1, left: 0, right: 0});
    expect(evaluateStoredScalarAt(cells, row, 2, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, getRangeValues: () => [],
      getCellValue: (_sheet, referenceRow, col) => ({kind: "number", value: referenceRow * 10 + col})})).toEqual({kind: "number", value: row * 11 + 21});
  }
});
