import {expect, it} from "vitest";
import {MAX_ROWS} from "@msheet/core/cell-address";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand} from "@msheet/workbook-runtime";

it.each([false, true])("inserted format-only records round-trip without literal results (formula: %s)", async formula => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 4}, error => {throw error;});
  const sheetId = "sheet-1", adapter = new RuntimeMsheetFormatAdapter({});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Header"},
      {row: 3, col: 0, input: formula ? "=2+3" : "5"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [
      {row: 0, col: 0, format: {bold: true}}, {row: 0, col: 1, format: {italic: true}},
    ]})).status).toBe("committed");
    const before = runtime.snapshot().document();
    expect(before.sheets[sheetId].cells).toHaveLength(3);
    expect(before.results.cells[sheetId]).toEqual([
      {row: 0, col: 0, data: {value: "Header"}}, {row: 3, col: 0, data: {value: {kind: "number", value: 5}}},
    ]);
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 1, count: 1})).status).toBe("committed");
    const live = runtime.snapshot().document();
    expect(live.sheets[sheetId].cells).toHaveLength(5);
    expect(live.sheets[sheetId].cells.filter(cell => cell.row === 1)).toEqual([
      {row: 1, col: 0, data: {content: {kind: "literal", input: "", value: null}, format: {bold: true}}},
      {row: 1, col: 1, data: {content: {kind: "literal", input: "", value: null}, format: {italic: true}}},
    ]);
    const saved = await adapter.export(live), native = await adapter.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]); expect(native.diagnostics).toEqual([]);
    expect(native.document).toEqual(live);
    expect(live.results.cells[sheetId]).toEqual([
      {row: 0, col: 0, data: {value: "Header"}}, {row: 4, col: 0, data: {value: {kind: "number", value: 5}}},
    ]);
    const loaded = loadWorkbookRuntime(live, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(live);} finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("formatting and clearing a blank cell publish no literal result, including an explicit default", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 4}, error => {throw error;});
  const sheetId = "sheet-1", adapter = new RuntimeMsheetFormatAdapter({});
  try {
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {bold: true}}]})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
    expect(runtime.snapshot().document().results.cells[sheetId]).toEqual([]);
    expect((await runtime.execute({kind: "cells.formatRanges", sheetId,
      ranges: [{start: {row: 0, col: 2}, end: {row: MAX_ROWS - 1, col: 2}}], format: {italic: true}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId,
      ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 2}}]})).status).toBe("committed");
    const live = runtime.snapshot().document();
    expect(live.sheets[sheetId].cells).toEqual([
      {row: 0, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
    ]);
    expect(live.results.cells[sheetId]).toEqual([]);
    const saved = await adapter.export(live), native = await adapter.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]); expect(native.diagnostics).toEqual([]); expect(native.document).toEqual(live);
  } finally {runtime.dispose();}
});

it.each([false, true])("cleared formatted values round-trip exactly with sparse results (existing formulas: %s)", async formula => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 4}, error => {throw error;});
  const sheetId = "sheet-1", adapter = new RuntimeMsheetFormatAdapter({});
  const commit = async (command: SingleWorkbookCommand) => {
    expect((await runtime.execute(command)).status).toBe("committed");
  };
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]});
    await commit({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]});
    if (formula) {
      await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=A1+1"}]});
      await commit({kind: "sheet.create", name: "Sheet2"});
      await commit({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=Sheet1!A1*2"}]});
    }
    await commit({kind: "cells.clearContent", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
    const live = runtime.snapshot().document();
    expect(live.sheets[sheetId].cells).toHaveLength(formula ? 2 : 1);
    expect(live.sheets[sheetId].cells.find(cell => cell.row === 0 && cell.col === 0)?.data).toEqual({
      content: {kind: "literal", input: "", value: null}, format: {bold: true},
    });
    expect(live.results.cells).toEqual(formula ? {
      [sheetId]: [{row: 0, col: 1, data: {value: {kind: "number", value: 1}}}],
      "sheet-2": [{row: 0, col: 0, data: {value: {kind: "number", value: 0}}}],
    } : {[sheetId]: []});
    const saved = await adapter.export(live), native = await adapter.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]);
    expect(native.diagnostics).toEqual([]);
    expect(native.document).toEqual(live);
    const loaded = loadWorkbookRuntime(live, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(live);} finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
