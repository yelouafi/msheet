import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("publishes and reloads detached table metadata and restores the pre-rename document", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  // Persistence is host-owned: observe complete committed snapshots and retain
  // detached bytes, mirroring the legacy test's JSON-backed persistence fixture.
  let saved = "";
  const unsubscribe = runtime.subscribe(() => {saved = JSON.stringify(runtime.snapshot().document());});
  const sheetId = "sheet-1", tableId = "table-1";
  try {
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "Product"}, {row: 0, col: 1, input: "Amount"}]});
    expect((await runtime.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
    expect(JSON.parse(saved).tables[tableId]).toMatchObject({name: "SalesData", sheetId});
    expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Tea"}}})).status).toBe("committed");
    const filteredTable = runtime.snapshot().tables[tableId], before = runtime.snapshot().document();
    expect(JSON.parse(saved).tables[tableId].filter.criteria[0]).toEqual({type: "equals", value: "Tea"});
    expect(before.tables[tableId]).toEqual(filteredTable);
    const result = await runtime.execute({kind: "table.rename", tableId, name: "RenamedSales"});
    expect(result.status).toBe("committed");
    expect(before.tables[tableId].name).toBe("SalesData");
    expect(JSON.parse(saved).tables[tableId].name).toBe("RenamedSales");
    if (result.status !== "committed") throw Error("Expected rename commit");
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect(Object.values(runtime.snapshot().tables).find(table => table.name === "SalesData")).toEqual(filteredTable);
    expect(Object.values(runtime.snapshot().tables).find(table => table.name === "RenamedSales")).toBeUndefined();
    const loaded = loadWorkbookRuntime(JSON.parse(saved), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {
        expect(loaded.runtime.snapshot().tables[tableId]).toMatchObject({id: tableId, name: "SalesData",
          columns: [{name: "Product", index: 0}, {name: "Amount", index: 1}], filter: {criteria: {0: {type: "equals", value: "Tea"}}}});
        expect(loaded.runtime.snapshot().document()).toEqual(before);
      } finally {loaded.runtime.dispose();}
    }
  } finally {unsubscribe(); runtime.dispose();}
});
