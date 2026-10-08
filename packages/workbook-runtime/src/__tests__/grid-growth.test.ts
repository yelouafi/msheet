import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("grows all existing grids and defaults without materializing cells or shrinking either axis", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Second"})).status).toBe("committed");
    expect((await runtime.execute({kind: "workbook.ensureGrid", rows: 1000000, cols: 3})).status).toBe("committed");
    expect(runtime.snapshot().document().defaultGrid).toEqual({rows: 1000000, cols: 10});
    for (const sheet of Object.values(runtime.snapshot().document().sheets)) {
      expect(sheet).toMatchObject({gridRows: 1000000, gridCols: 10}); expect(sheet.cells).toEqual([]);
    }
    expect((await runtime.execute({kind: "sheet.create", name: "Third"})).status).toBe("committed");
    expect(runtime.snapshot().sheet("sheet-3")).toMatchObject({rows: 1000000, columns: 10});
  } finally {runtime.dispose();}
});

it("rejects invalid growth and rolls back a batch without publishing an earlier growth", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    const before = runtime.snapshot();
    for (const rows of [0, -1, 1.5, NaN, Infinity, Number.MAX_SAFE_INTEGER]) {
      expect(await runtime.execute({kind: "workbook.ensureGrid", rows, cols: 10})).toMatchObject({status: "rejected", code: "invalidGridSize"});
      expect(runtime.snapshot()).toBe(before);
    }
    expect(await runtime.execute({kind: "sheet.ensureGrid", sheetId: "missing", rows: 40, cols: 20})).toMatchObject({status: "rejected", code: "missingSheet"});
    expect(await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "workbook.ensureGrid", rows: 40, cols: 20},
      {kind: "sheet.ensureGrid", sheetId: "missing", rows: 40, cols: 20},
    ]})).toMatchObject({status: "rejected", code: "missingSheet"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("extends structurally captured named-formula caller bindings through explicit grid growth", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "name.setFormula", name: "Value", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=$A$1"})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.ensureGrid", sheetId, rows: 25, cols: 12})).status).toBe("committed");
    const grown = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
    expect(grown.status).toBe("loaded");
    if (grown.status !== "loaded") throw Error(JSON.stringify(grown));
    try {expect(grown.runtime.snapshot().document()).toEqual(runtime.snapshot().document());}
    finally {grown.runtime.dispose();}
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 24, col: 11, input: "=Value"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 24, col: 11})?.value).toEqual({kind: "number", value: 7});
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().cell(sheetId, {row: 24, col: 11})?.value).toEqual({kind: "number", value: 7});}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("retains imported worksheet identities that match object prototype keys", async () => {
  const {prepareGridGrowth} = await import("../features/grid-growth");
  const {createCalculationBudget, resolveCalculationLimits} = await import("../model/calculation-limits");
  const current = {["__proto__"]: {gridRows: 20, gridCols: 10}};
  const result = prepareGridGrowth(current, {rows: 20, cols: 10}, "__proto__", {rows: 25, cols: 12},
    createCalculationBudget(resolveCalculationLimits()));
  expect(Object.keys(result!.grids)).toEqual(["__proto__"]);
  expect(result!.grids["__proto__"]).toEqual({gridRows: 25, gridCols: 12});
  expect(current["__proto__"]).toEqual({gridRows: 20, gridCols: 10});
});
