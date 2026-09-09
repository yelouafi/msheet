import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

import {buildDateSerial} from "@msheet/core/temporal";

it("evaluates date-specific range filter criteria by calendar day", async () => {
  const f = fixture();
  try {
    const jan1 = buildDateSerial(2024, 1, 1);
    const jan2 = buildDateSerial(2024, 1, 2);
    const jan3 = buildDateSerial(2024, 1, 3);

    await f.write(0, 0, "Due");
    await f.write(1, 0, "2024-01-01");
    await f.write(2, 0, "2024-01-02");
    await f.write(3, 0, "2024-01-02 15:00");
    await f.write(4, 0, "2024-01-03");
    await f.write(5, 0, "pending");

    expect(f.value(1, 0)).toBe(jan1);
    expect(f.value(2, 0)).toBe(jan2);
    expect(f.value(4, 0)).toBe(jan3);

    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 5, col: 0 },
    };

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: bounds.topLeft, end: bounds.bottomRight}, hasHeaders: true, criteria: { 0: { type: "dateEquals", value: jan2 } }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filters.default?.criteria[0]).toEqual({
      type: "dateEquals",
      value: jan2,
    });
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true, 4: true, 5: true });

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: bounds.topLeft, end: bounds.bottomRight}, hasHeaders: true, criteria: { 0: { type: "dateBefore", value: jan2 } }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true, 3: true, 4: true, 5: true });

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: bounds.topLeft, end: bounds.bottomRight}, hasHeaders: true, criteria: { 0: { type: "dateAfter", value: jan2 } }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 1: true, 2: true, 3: true, 5: true });

    expect(await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: bounds.topLeft, end: bounds.bottomRight}, hasHeaders: true, criteria: { 0: { type: "dateNotEquals", value: jan2 } }})).toBe("committed");
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({ 2: true, 3: true });
  } finally {f.runtime.dispose();}
});


it("adds, removes, and renames sheets", async () => {
  const f = fixture();
  try {
    await f.commit({kind: "sheet.create", name: "Sheet2"});
    const order = f.runtime.snapshot().document().sheetOrder;
    const secondSheetId = order.find(id => id !== sheetId)!;
    expect(order).toHaveLength(2);
    expect(secondSheetId).toBeDefined();
    expect(await f.commit({kind: "sheet.rename", sheetId: secondSheetId, name: "Planning"})).toBe("committed");
    expect(f.runtime.snapshot().sheet(secondSheetId).name).toBe("Planning");
    expect(await f.commit({kind: "sheet.delete", sheetId: secondSheetId})).toBe("committed");
    expect(f.runtime.snapshot().document().sheetOrder).toEqual([sheetId]);
  } finally {f.runtime.dispose();}
});

it("does not remove the last remaining sheet", async () => {
  const f = fixture();
  try {
    const before = f.runtime.snapshot();
    expect((await f.runtime.execute({kind: "sheet.delete", sheetId})).status).toBe("rejected");
    expect(f.runtime.snapshot().document().sheetOrder).toHaveLength(1);
    expect(f.runtime.snapshot()).toBe(before);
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
  return { get runtime() {return runtime;}, commit,
    write: (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
    value: (row: number, col: number) => {
      const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
      return value && typeof value === "object" && value.kind === "number" ? value.value : value;
    },
    replace: (document: unknown) => {const replacement = load(document); runtime.dispose(); runtime = replacement;},
  };
}
function compareCells(left: WorkbookRuntime, right: WorkbookRuntime) {
  for (const sheetId of right.snapshot().document().sheetOrder) for (let row = 0; row < 6; row++) for (let col = 0; col < 6; col++) expect(left.snapshot().cell(sheetId, {row, col})).toEqual(right.snapshot().cell(sheetId, {row, col}));
}
