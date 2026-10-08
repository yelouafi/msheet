import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

const sheetId = "sheet-1", tableId = "table-1";

it("rejects overlapping and out-of-grid table resize batches without publishing partial geometry", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    for (const [name, row] of [["Orders", 0], ["Archive", 3]] as const) {
      expect((await runtime.execute({kind: "table.create", sheetId, name, start: {row, col: 0}, end: {row: row + 1, col: 1}})).status).toBe("committed");
    }
    const before = runtime.snapshot();
    let publications = 0;
    runtime.subscribe(() => publications++);
    for (const bodyRows of [3, 20]) {
      expect((await runtime.execute({kind: "workbook.batch", commands: [
        {kind: "table.resizeColumns", tableId, columns: 1, totalsContentPolicy: "reject"},
        {kind: "table.resizeRows", tableId, bodyRows, newRowsPolicy: "preserve", totalsContentPolicy: "reject"},
      ]})).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 0}, end: {row: 1, col: 1}});
    }
    expect(publications).toBe(0);
  } finally {runtime.dispose();}
});

it("removes the final active table filter when shrinking columns and restores it through history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    const rows = [["Product", "Amount", "Region"], ["Tea", "10", "West"], ["Coffee", "20", "East"]];
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 2}})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {2: {type: "equals", value: "West"}}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(before.document().results.filteredRows[sheetId]).toEqual({2: true});
    const result = await runtime.execute({kind: "table.resizeColumns", tableId, columns: 2, totalsContentPolicy: "reject"});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].filter).toBeUndefined();
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({});
    const after = runtime.snapshot().document();
    if (result.status !== "committed") throw Error("Expected resize commit");
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
