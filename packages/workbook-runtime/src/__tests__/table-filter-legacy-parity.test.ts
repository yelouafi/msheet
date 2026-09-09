import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {normalizeDocumentColor} from "@msheet/core/document-colors";
const sheetId = "sheet-1";

import type {WorksheetFilterCriterion} from "@msheet/core/types";

it("stores table filters on table metadata and applies them to row visibility", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "Status");
    await f.write(0, 1, "Amount");
    await f.write(1, 0, "Open");
    await f.write(1, 1, "12");
    await f.write(2, 0, "Closed");
    await f.write(2, 1, "8");
    await f.write(3, 0, "Open");
    await f.write(3, 1, "15");

    const table = await f.createTable();
    expect(table).not.toBeNull();
    const target = { kind: "table" as const, sheetId, tableId: table!.id };

    expect(await f.criterion(target.tableId, 0, { type: "equals", value: "Open" })).toBe("committed");
    expect(f.runtime.snapshot().document().tables[table!.id]?.filter?.criteria[0]).toEqual({
      type: "equals",
      value: "Open",
    });
    expect(f.runtime.snapshot().document().sheets[sheetId].filters).toBeUndefined();
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true });
    expect(await f.commit({kind: "filter.remove", target: {kind: "range", sheetId}})).toBe("unchanged");

    expect(await f.criterion(target.tableId, 1, { type: "greaterThan", value: 12 })).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true, 2: true });

    expect(await f.criterion(target.tableId, 0, null)).toBe("committed");
    expect(f.runtime.snapshot().document().tables[table!.id]?.filter?.criteria).toEqual({
      1: { type: "greaterThan", value: 12 },
    });
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true, 2: true });

    expect(await f.commit({kind: "filter.remove", target})).toBe("committed");
    expect(f.runtime.snapshot().document().tables[table!.id]?.filter).toBeUndefined();
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
  } finally {f.runtime.dispose();}
});

it("sorts table filter targets and stores sort state on table metadata", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "Status");
    await f.write(0, 1, "Amount");
    await f.write(1, 0, "Pending");
    await f.write(1, 1, "30");
    await f.write(2, 0, "Open");
    await f.write(2, 1, "10");
    await f.write(3, 0, "Closed");
    await f.write(3, 1, "20");

    const table = await f.createTable();
    expect(table).not.toBeNull();
    const target = { kind: "table" as const, sheetId, tableId: table!.id };

    expect(await f.commit({kind: "table.sort", tableId: target.tableId, keys: [{kind: "value", col: 0, order: "asc"}]})).toBe("committed");
    expect(f.runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("Closed");
    expect(f.runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.input).toBe("Open");
    expect(f.runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.input).toBe("Pending");
    expect(f.runtime.snapshot().document().tables[table!.id]?.filter?.sort).toEqual({
      kind: "value",
      col: 0,
      order: "asc",
    });
    expect(f.runtime.snapshot().document().sheets[sheetId].filters).toBeUndefined();

    await f.commit({kind: "cells.format", sheetId, writes: [{ row: 2, col: 0 }].map(cell => ({...cell, format: { bgColor: "#34A853" }}))});
    expect(await f.commit({kind: "table.sort", tableId: target.tableId, keys: [{kind: "color", col: 0, target: "bgColor", color: "#34A853"}]})).toBe("committed");
    expect(f.runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("Open");
    expect(f.runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.format?.bgColor).toBe(normalizeDocumentColor("#34A853"));
    expect(f.runtime.snapshot().document().tables[table!.id]?.filter?.sort).toEqual({
      kind: "color",
      col: 0,
      target: "bgColor",
      color: "#34a853",
    });
  } finally {f.runtime.dispose();}
});


function fixture() {
  let runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const load = (document: unknown) => {
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    return loaded.runtime;
  };
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    if (result.status === "unchanged") {expect(runtime.snapshot()).toBe(before); return result.status;}
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = load(JSON.parse(JSON.stringify(after)));
    try {expect(loaded.snapshot().document()).toEqual(after); compareCells(loaded, runtime); expect(loaded.snapshot().sheet(sheetId).filteredRows).toEqual(runtime.snapshot().sheet(sheetId).filteredRows);} finally {loaded.dispose();}
    return result.status;
  }
  async function criterion(tableId: string, column: number, value: WorksheetFilterCriterion | null) {
    const criteria: Record<number, WorksheetFilterCriterion> = JSON.parse(JSON.stringify(runtime.snapshot().document().tables[tableId].filter?.criteria ?? {}));
    if (value === null) delete criteria[column]; else criteria[column] = value;
    return commit({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria});
  }
  async function createTable() {
    const previous = new Set(Object.keys(runtime.snapshot().document().tables));
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 1}});
    const created = Object.values(runtime.snapshot().document().tables).filter(table => !previous.has(table.id));
    expect(created).toHaveLength(1);
    return created[0];
  }
  return {createTable, criterion, get runtime() {return runtime;}, commit,
    write: (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
    value: (row: number, col: number) => {
      const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
      return value && typeof value === "object" && value.kind === "number" ? value.value : value;
    },
    replace: (document: unknown) => {const replacement = load(document); runtime.dispose(); runtime = replacement;},
  };
}
function compareCells(left: WorkbookRuntime, right: WorkbookRuntime) {
  for (let row = 0; row < 4; row++) for (let col = 0; col < 6; col++) expect(left.snapshot().cell(sheetId, {row, col})).toEqual(right.snapshot().cell(sheetId, {row, col}));
}
