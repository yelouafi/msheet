import {captureEvaluationClock} from "@msheet/core/temporal";
import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {WorkbookRuntime as InternalRuntime} from "../WorkbookRuntime";
import {VersionStore, type PreparedVersion} from "../internal/version-store";
import {ownData, type Immutable} from "../internal/owned-data";
import {prepareWorkbookCommand} from "../prepare-command";
import {createFormulaEnvironment} from "../formula-environment";
import {resolveCalculationLimits} from "../model/calculation-limits";
import {createWorkbookSnapshot} from "../create-workbook-snapshot";
import type {WorkbookState} from "../model/workbook";

const sheetId = "sheet-1", ownerId = "sheet-2";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const removeColumn: WorkbookCommand = {kind: "range.shiftCells", sheetId, axis: "column", operation: "delete", range: range(1, 2, 2, 2)};
const removeCell: WorkbookCommand = {kind: "range.shiftCells", sheetId, axis: "row", operation: "delete", range: range(1, 1)};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot().document();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after);
}
async function tableFixture(runtime: WorkbookRuntime, rules = false) {
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row: 1, col: index + 1, input}))});
  await commit(runtime, {kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 3}});
  await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
  await commit(runtime, {kind: "cells.write", sheetId: ownerId, writes: [{row: 0, col: 0, input: "=T[Removed]"}]});
  if (rules) {
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: ownerId, definition: {
      ranges: [range(1, 0)], condition: {type: "formula", formula: "=T[Removed]>0"}, format: {bold: true},
    }});
    await commit(runtime, {kind: "dataValidation.create", sheetId: ownerId, definition: {
      ranges: [range(2, 0)], condition: {kind: "customFormula", formula: "=T[Removed]>0", formulaAnchor: {row: 2, col: 0}},
      allowBlank: true, invalidBehavior: "reject",
    }});
  }
}
async function canApply(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect((await loaded.runtime.execute(command)).status).toBe("committed");}
  finally {loaded.runtime.dispose();}
}

it("rejects retained public-cell mutation without invalidating a table-column deletion", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {});
  try {
    await tableFixture(runtime);
    const retained = runtime.snapshot(), document = retained.document(), cells = document.sheets[ownerId].cells;
    await canApply(runtime, removeColumn);
    expect(() => Object.assign(cells, {"0,0": {input: "=silently discarded", value: null}})).toThrow();
    expect(() => Object.assign(cells[0].data, {input: "=silently discarded"})).toThrow();
    expect(runtime.snapshot()).toBe(retained);
    expect(runtime.snapshot().document()).toEqual(document);
    await canApply(runtime, removeColumn);
    await commit(runtime, removeColumn);
    expect(runtime.snapshot().cellEditorInput(ownerId, {row: 0, col: 0})).toBe("=#REF!");
    expect(retained.cellEditorInput(ownerId, {row: 0, col: 0})).toBe("=T[Removed]");
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

// Exercise the sole publication authority with real workbook preparation rather
// than manufacturing an old mutable structural-plan API on the public facade.
function planning(state: Immutable<WorkbookState>) {
  const store = new VersionStore<WorkbookState>(state, () => {}), registry = createFormulaEnvironment([]), limits = resolveCalculationLimits();
  const prepare = (command: WorkbookCommand) => {
    const base = store.read(), result = prepareWorkbookCommand(base, ownData(command), registry, limits, captureEvaluationClock(new Date(0)));
    expect(result.status, JSON.stringify(result)).toBe("prepared");
    if (result.status !== "prepared") throw Error(JSON.stringify(result));
    return {base, candidate: result.state, handle: store.prepare(base, result.state)};
  };
  const snapshot = () => createWorkbookSnapshot(store.read(), limits, registry);
  return {store, prepare, snapshot};
}

it("binds delete preparations to their store and rejects every forged structural field", async () => {
  const seed = new InternalRuntime({rows: 8, cols: 8}, () => {});
  try {
    await commit(seed, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "remove"}, {row: 2, col: 1, input: "survivor"}]});
    const {store, prepare, snapshot} = planning(seed.read().state), foreign = planning(seed.read().state);
    const prepared = prepare(removeCell), original = snapshot().document(), listen = vi.fn();
    store.subscribe(listen);
    expect(Object.isFrozen(prepared.handle)).toBe(true);
    expect(foreign.store.publish(prepared.handle)).toEqual({ok: false, reason: "foreign"});
    // An opaque handle exposes no editable descriptor. Adding any old descriptor
    // field cannot change it, and copying the handle loses publication authority.
    const mismatches = {axis: "column", kind: "insert", start: 2, count: 2, limit: 7,
      targetSheetId: `${sheetId}-other`, targetSheetName: "Sheet1 other", orthogonalStart: 2, orthogonalEnd: 2};
    for (const [field, value] of Object.entries(mismatches)) {
      expect(Reflect.set(prepared.handle, field, value), field).toBe(false);
      expect(store.publish({...prepared.handle, [field]: value} as PreparedVersion), field).toEqual({ok: false, reason: "foreign"});
      expect(store.read()).toBe(prepared.base);
      expect(snapshot().document()).toEqual(original);
    }
    expect(listen).not.toHaveBeenCalled();
    expect(store.publish(prepared.handle).ok).toBe(true);
    expect(listen).toHaveBeenCalledTimes(1);
    expect(snapshot().cell(sheetId, {row: 1, col: 1})?.value).toBe("survivor");
    expect(store.publish(prepared.handle)).toEqual({ok: false, reason: "foreign"});
  } finally {seed.dispose();}
});

it("rejects a stale delete preparation while fresh preparation preserves newer cells", async () => {
  const seed = new InternalRuntime({rows: 8, cols: 8}, () => {});
  try {
    await commit(seed, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "remove"}]});
    const {store, prepare, snapshot} = planning(seed.read().state), stale = prepare(removeCell);
    const newer = prepare({kind: "cells.write", sheetId, writes: [{row: 0, col: 7, input: "newer state"}]});
    expect(store.publish(newer.handle).ok).toBe(true);
    const current = store.read(), document = snapshot().document(), listener = vi.fn(); store.subscribe(listener);
    const fresh = prepare(removeCell);
    expect(() => store.prepare(stale.base, fresh.candidate)).toThrow("current");
    expect(store.publish(stale.handle)).toEqual({ok: false, reason: "stale"});
    expect(store.read()).toBe(current);
    expect(snapshot().document()).toEqual(document);
    expect(snapshot().cell(sheetId, {row: 0, col: 7})?.value).toBe("newer state");
    expect(listener).not.toHaveBeenCalled();
    expect(store.publish(fresh.handle).ok).toBe(true);
    expect(snapshot().cell(sheetId, {row: 0, col: 7})?.value).toBe("newer state");
    expect(snapshot().cell(sheetId, {row: 1, col: 1})).toBeUndefined();
    expect(listener).toHaveBeenCalledTimes(1);
  } finally {seed.dispose();}
});

it("keeps prepared delete state immutable across publication and later rule edits", async () => {
  const seed = new InternalRuntime({rows: 8, cols: 8}, () => {});
  try {
    await tableFixture(seed, true);
    const {store, prepare, snapshot} = planning(seed.read().state), prepared = prepare(removeColumn);
    const candidate = cloneData(prepared.candidate);
    const publication = store.publish(prepared.handle);
    expect(publication.ok).toBe(true);
    expect(prepared.candidate).toEqual(candidate);
    expect(snapshot().cellEditorInput(ownerId, {row: 0, col: 0})).toBe("=#REF!");
    const retained = snapshot(), document = retained.document(), sheet = document.sheets[ownerId];
    const cf = sheet.conditionalFormats![0], dv = sheet.dataValidationRules![0];
    expect(cf.condition).toMatchObject({type: "formula", formula: "=#REF!>0"});
    expect(dv.condition).toMatchObject({kind: "customFormula", formula: "=#REF!>0"});
    expect(() => Object.assign(cf.condition, {formula: "=mutated after commit"})).toThrow();
    expect(() => Object.assign(dv.condition, {formula: "=mutated after commit"})).toThrow();
    expect(prepared.candidate).toEqual(candidate);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      const runtime = loaded.runtime;
      await commit(runtime, {kind: "conditionalFormat.update", sheetId: ownerId, ruleId: cf.id, definition: {
        ranges: [range(1, 0)], condition: {type: "formula", formula: "=TRUE"}, format: {bold: true},
      }});
      await commit(runtime, {kind: "dataValidation.update", sheetId: ownerId, ruleId: dv.id, definition: {
        ranges: [range(2, 0)], condition: {kind: "customFormula", formula: "=TRUE", formulaAnchor: {row: 2, col: 0}}, allowBlank: true, invalidBehavior: "reject",
      }});
      expect(prepared.candidate).toEqual(candidate);
      expect(retained.document()).toEqual(document);
    } finally {loaded.runtime.dispose();}
    if (!publication.ok) throw Error(publication.reason);
    expect(store.restore(publication.commit.history, "undo").ok).toBe(true);
    expect(snapshot().document()).toEqual(seed.snapshot().document());
    expect(store.restore(publication.commit.history, "redo").ok).toBe(true);
    expect(snapshot().document()).toEqual(document);
    expect(prepared.candidate).toEqual(candidate);
  } finally {seed.dispose();}
});

// Workbook internals contain BigInts, so a JSON round-trip is not a lossless
// comparison copy here. Preserve every plain-data field and primitive value.
function cloneData(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(cloneData);
  if (value && typeof value === "object") return Object.fromEntries(Object.entries(value).map(([key, child]) => [key, cloneData(child)]));
  return value;
}
