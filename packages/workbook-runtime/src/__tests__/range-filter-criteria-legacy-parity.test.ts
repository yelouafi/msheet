import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

import type {WorksheetFilterCriterion} from "@msheet/core/types";

it("evaluates text, blank, and numeric range filter criteria", async () => {
  const f = fixture();
  try {
    await f.write(0, 0, "Name");
    await f.write(0, 1, "Amount");
    await f.write(1, 0, "Alpha");
    await f.write(1, 1, "12");
    await f.write(2, 0, "Beta");
    await f.write(2, 1, "8");
    await f.write(3, 0, "");
    await f.write(3, 1, "15");

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: { 0: { type: "contains", value: "alp" } }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true, 3: true });

    expect(await f.criterion(1, { type: "greaterThan", value: 10 })).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filters.default?.criteria[1]).toEqual({
      type: "greaterThan",
      value: 10,
    });
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true, 3: true });

    expect(await f.criterion(0, null)).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filters.default?.criteria).toEqual({
      1: { type: "greaterThan", value: 10 },
    });
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true });

    expect(await f.criterion(1, null)).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filters.default?.criteria).toEqual({});
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: { 0: { type: "blank" } }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true, 2: true });

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: {
        0: { type: "nonBlank" },
        1: { type: "greaterThan", value: 10 },
      }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true, 3: true });

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: {
        0: { type: "oneOf", values: ["Beta"], includeBlank: true },
      }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true });

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: {
        0: { type: "beginsWith", value: "al" },
      }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true, 3: true });

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: {
        0: {
          type: "compound",
          operator: "or",
          criteria: [
            { type: "beginsWith", value: "al" },
            { type: "endsWith", value: "ta" },
          ],
        },
      }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 3: true });

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: {
        0: {
          type: "compound",
          operator: "and",
          criteria: [
            { type: "contains", value: "a" },
            { type: "notEndsWith", value: "a" },
          ],
        },
      }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true, 2: true, 3: true });

    await f.commit({kind: "cells.format", sheetId, writes: [{ row: 1, col: 0 }, { row: 3, col: 0 }].map(cell => ({...cell, format: { bgColor: "#34A853" }}))});
    await f.commit({kind: "cells.format", sheetId, writes: [{ row: 2, col: 0 }].map(cell => ({...cell, format: { textColor: "#EA4335" }}))});

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: {
        0: { type: "color", target: "bgColor", color: "#34A853" },
      }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true });

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, criteria: {
        0: { type: "color", target: "textColor", color: "#EA4335" },
      }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true, 3: true });
  } finally {f.runtime.dispose();}
});

it("routes range filters through filter targets", async () => {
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

    const target = { kind: "range" as const, sheetId };
    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    };

    expect(await f.commit({kind: "filter.set", target, range: {start: bounds.topLeft, end: bounds.bottomRight}, hasHeaders: true, criteria: {
      0: { type: "equals", value: "Open" },
    }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true });

    expect(await f.criterion(1, { type: "greaterThan", value: 12 })).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true, 2: true });

    expect(await f.criterion(0, null)).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true, 2: true });

    expect(await f.commit({kind: "filter.remove", target})).toBe("committed");
    expect(f.runtime.snapshot().document().sheets[sheetId].filters).toBeUndefined();
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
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
  async function criterion(column: number, value: WorksheetFilterCriterion | null) {
    const criteria: Record<number, WorksheetFilterCriterion> = JSON.parse(JSON.stringify(runtime.snapshot().sheet(sheetId).filters.default.criteria));
    if (value === null) delete criteria[column]; else criteria[column] = value;
    return commit({kind: "filter.set", target: {kind: "range", sheetId}, criteria});
  }
  return {criterion, get runtime() {return runtime;}, commit,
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
