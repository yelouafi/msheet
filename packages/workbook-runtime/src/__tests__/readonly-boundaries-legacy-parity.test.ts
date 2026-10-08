import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

// The test host provides structuredClone; the headless package excludes DOM libs.
declare const structuredClone: <T>(value: T) => T;

it("keeps implementation authority inaccessible behind the frozen public runtime", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    for (const key of ["kernel", "state", "read", "prepare", "coordinator"]) {
      expect(Reflect.ownKeys(runtime)).not.toContain(key); expect(Reflect.get(runtime, key)).toBeUndefined();
      expect(Reflect.set(runtime, key, {state: {hostile: true}})).toBe(false);
    }
    expect(Object.isFrozen(runtime)).toBe(true);
    const {execute, snapshot} = runtime;
    expect((await execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "source"}]})).status).toBe("committed");
    expect(snapshot().sheets).toHaveLength(1); expect(snapshot().cellEditorInput("sheet-1", {row: 0, col: 0})).toBe("source");
  } finally {runtime.dispose();}
});

it("exposes only immutable descriptor values and permits detached document clones", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "source"}]})).status).toBe("committed");
    const snapshot = runtime.snapshot(), descriptor = Object.getOwnPropertyDescriptor(snapshot, "sheets")!, descriptors = Object.getOwnPropertyDescriptors(snapshot);
    expect(descriptor.value).toBe(snapshot.sheets); expect(descriptors.sheets.value).toBe(snapshot.sheets);
    for (const value of [descriptor.value, descriptors.sheets.value]) {
      expect(() => {value[0].name = "hostile";}).toThrow(); expect(() => {value.push({id: "hostile"});}).toThrow();
      expect(() => Object.defineProperty(value, "hostile", {value: {}})).toThrow();
    }
    const cell = snapshot.cell("sheet-1", {row: 0, col: 0})!;
    expect(() => Object.defineProperty(cell, "input", {value: "hostile"})).toThrow();
    expect(() => Object.setPrototypeOf(cell, {hostile: true})).toThrow();
    expect(() => structuredClone(snapshot)).toThrow();
    const document = snapshot.document(), clone = structuredClone(document);
    expect(clone).toEqual(document); Reflect.set(clone.sheets["sheet-1"], "name", "Hostile");
    expect(snapshot.sheet("sheet-1").name).toBe("Sheet1"); expect(snapshot.cellEditorInput("sheet-1", {row: 0, col: 0})).toBe("source");
    expect(runtime.snapshot()).toBe(snapshot);
  } finally {runtime.dispose();}
});

it("owns loaded formula and table graphs before caching deletion availability", async () => {
  const seed = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1", ownerId = "sheet-2";
  let document;
  try {
    const commit = async (command: WorkbookCommand) => {expect((await seed.execute(command)).status).toBe("committed");};
    await commit({kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row: 1, col: index + 1, input}))});
    await commit({kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 3}});
    await commit({kind: "sheet.create", name: "Sheet2"});
    await commit({kind: "cells.write", sheetId: ownerId, writes: [{row: 0, col: 0, input: "=T[Removed]"}]});
    document = JSON.parse(JSON.stringify(seed.snapshot().document()));
  } finally {seed.dispose();}
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, query = {sheetId, operation: "delete" as const, axis: "column" as const, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}};
  try {
    const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    try {
      const available = await runtime.checkCellShift(query); expect(available).toMatchObject({status: "available", revision: before.revision});
      document.sheets[ownerId].cells[0].data.content = {kind: "formula", formula: "=1"};
      document.results.cells[ownerId][0].data.value = {kind: "number", value: 1};
      document.tables["table-1"].columns[1].name = "Hostile"; document.sheetOrder.reverse(); document.customColors = ["#badbad"];
      expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(original);
      expect(before.sheets.map(sheet => sheet.id)).toEqual([sheetId, ownerId]); expect(before.customColors).toEqual([]);
      expect(before.cellEditorInput(ownerId, {row: 0, col: 0})).toBe("=T[Removed]"); expect(before.tables["table-1"].columns[1].name).toBe("Removed");
      expect(await runtime.checkCellShift(query)).toBe(available); expect(listener).not.toHaveBeenCalled();
      const result = await runtime.execute({kind: "range.shiftCells", ...query}); expect(result.status).toBe("committed");
      if (result.status !== "committed") throw Error(JSON.stringify(result));
      expect(runtime.snapshot().cellEditorInput(ownerId, {row: 0, col: 0})).toBe("=#REF!"); expect(listener).toHaveBeenCalledTimes(1);
      expect(before.document()).toEqual(original);
      expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});
