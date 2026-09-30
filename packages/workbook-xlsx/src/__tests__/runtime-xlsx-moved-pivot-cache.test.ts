import {expect, it, vi} from "vitest";
import {readXlsx} from "@msheet/xlsx";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseXlsxWorkbook} from "../index";
import {serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
vi.mock("@msheet/workbook", () => {throw Error("Use the current runtime.");});

it.each([false, true])("exports the current manual Pivot source location while retaining its cached values (cross-sheet=%s)", async crossSheet => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, error => {throw error;});
  const sourceSheetId = "sheet-1", targetSheetId = crossSheet ? "sheet-2" : sourceSheetId;
  try {
    if (crossSheet) expect(await runtime.execute({kind: "sheet.create", name: "Moved"})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.write", sheetId: sourceSheetId, writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "pivot.create", name: "Report", sheetId: sourceSheetId, anchor: {row: 0, col: 5},
      source: {kind: "range", sheetId: sourceSheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false, measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]},
    })).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.write", sheetId: sourceSheetId, writes: [{row: 1, col: 0, input: "99"}]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "range.move", sourceSheetId, targetSheetId,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, targetStart: {row: 4, col: 2}})).toMatchObject({status: "committed"});
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document), parsed = await parseXlsxWorkbook(exported.bytes);
    expect(exported.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    const targetName = crossSheet ? "Moved" : "Sheet1";
    const target = Object.values(parsed.document.sheets).find(sheet => sheet.name === targetName)!;
    const raw = await readXlsx(exported.bytes);
    const reportSheet = raw.workbook.sheets.find(sheet => sheet.name === "Sheet1")!;
    expect(target.cells["5,2"]?.value).toEqual({kind: "number", value: 99});
    expect(reportSheet.cells.find(cell => cell.row === 1 && cell.col === 6)?.value).toEqual({kind: "number", value: 10});
    const owner = Object.values(parsed.document.pivotTables!)[0];
    expect(parsed.document.pivotSources![owner.sourceId]).toMatchObject({kind: "range", sheetId: target.id,
      range: {start: {row: 4, col: 2}, end: {row: 5, col: 2}}});
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {time: 1000, randomSeed: 42});
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(imported.document);}
    finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

it.each(["insert", "delete"] as const)("exports a structurally resized manual source with its retained cache (%s)", async operation => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["Amount", "10", "20", "30"].map((input, row) => ({row, col: 0, input}))})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "sheet.create", name: "Report"})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "pivot.create", name: "Totals", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false, measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]},
    })).toMatchObject({status: "committed"});
    const retained = runtime.snapshot().document().results.pivots["pivot-1"];
    expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation, index: 2, count: 1})).toMatchObject({status: "committed"});
    const before = runtime.snapshot(), document = before.document();
    expect(document.results.pivots["pivot-1"].sourceSnapshot.records).toEqual(retained.sourceSnapshot.records);
    const exported = await serializeRuntimeXlsxWorkbook(document), parsed = await parseXlsxWorkbook(exported.bytes);
    expect(exported.warnings).toEqual([]);
    expect(parsed.warnings).toEqual([]);
    const pivot = Object.values(parsed.document.pivotTables!)[0];
    expect(parsed.document.pivotSources![pivot.sourceId]).toMatchObject({kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: operation === "insert" ? 4 : 2, col: 0}}});
    const raw = await readXlsx(exported.bytes);
    expect(raw.workbook.sheets.find(sheet => sheet.name === "Report")!.cells.find(cell => cell.row === 1 && cell.col === 1)?.value).toEqual({kind: "number", value: 60});
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {time: 1000, randomSeed: 42});
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(imported.document);
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 60});
    }
    finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});
