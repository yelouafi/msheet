import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument,
  type WorkbookCommand, type WorkbookPasteSpecialOptions, type WorkbookRangeCopySource} from "../index";
const id = "sheet-1", dest = "sheet-2";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const columns = area(0, 2, 1048575, 3), rows = area(3, 0, 6, 16383);
const yellow = {bgColor: "#ffff00", displayFormat: "0.00"}, red = {bgColor: "#ff0000"}, green = {bgColor: "#00ff00"};
const group = (id: string, start: number, end: number, collapsed = false) => ({id, start, end, collapsed});
const record = (row: number, col: number, input: string, format?: object) => ({row, col,
  data: {content: {kind: "literal", input, value: input || null}, ...(format ? {format} : {})}});
function document() {
  const seed = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  Object.assign(doc.sheets[id], {columnWidths: {2: 30, 3: 20}, hiddenColumns: {3: true}, rowHeights: {3: 40, 4: 30}, hiddenRows: {4: true},
    columnFormats: [{start: 2, end: 2, format: yellow}, {start: 3, end: 3, format: red}],
    rowFormats: [{start: 3, end: 3, format: green}, {start: 4, end: 4, format: red}],
    columnGroups: [group("source-col", 2, 3)], rowGroups: [group("source-row", 3, 6), group("source-inner", 3, 4)],
    cells: [record(0, 2, "c"), record(0, 3, "d"), record(1, 3, "hidden", {...red, bold: true}), record(3, 0, "row4"), record(4, 0, "row5")]});
  doc.sheets[dest] = {...doc.sheets[id], id: dest, name: "Destination", gridRows: 40, gridCols: 30, columnWidths: {4: 99}, hiddenColumns: {},
    rowHeights: {}, hiddenRows: {}, columnFormats: [{start: 4, end: 5, format: green}], 
    columnGroups: [group("deep1", 4, 8), group("deep2", 4, 7), group("deep3", 4, 6)],
    rowGroups: [group("rdeep1", 19, 25), group("rdeep2", 19, 24), group("rdeep3", 19, 23)],
    cells: [record(0, 4, "keep"), record(29, 4, "old", {...green, italic: true}), record(19, 20, "old-row")]};
  delete doc.sheets[dest].rowFormats;
  doc.sheetOrder.push(dest); doc.results.cells[dest] = []; doc.results.formulaEvaluations[dest] = []; doc.results.filteredRows[dest] = {};
  return doc;
}
function load(doc = document(), calculationLimits = {}) {
  const result = loadWorkbookRuntime(doc, {resultAgreement: "recompute", formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits}, error => {throw error;});
  if (result.status !== "loaded") throw Error(result.message);
  return result.runtime;
}
type Runtime = ReturnType<typeof load>;
function command(source: WorkbookRangeCopySource, targetRange = area(0, 4, 9, 5), mode: WorkbookPasteSpecialOptions["mode"] = "formats", options: Partial<WorkbookPasteSpecialOptions> = {}): WorkbookCommand {
  return {kind: "range.pasteSpecial", sources: [source], targetSheetId: dest, targetRange,
    options: {mode, operation: "none", skipBlanks: false, transpose: false, ...options}};
}
const sheet = (runtime: Runtime) => runtime.snapshot().document().sheets[dest];
async function history(runtime: Runtime, cmd: WorkbookCommand, assert: () => void) {
  const before = runtime.snapshot().document(), result = await runtime.execute(cmd);
  expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  assert(); const after = runtime.snapshot().document();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
}
it("Formats columns transfers axis owners and overwrites outline depth without content or dense format records", async () => {
  const runtime = load();
  try {await history(runtime, command(runtime.snapshot().captureRange(id, columns)), () => {
    expect(sheet(runtime).columnWidths).toEqual({4: 30, 5: 20}); expect(sheet(runtime).hiddenColumns).toEqual({5: true});
    expect(runtime.snapshot().authoredFormat(dest, {row: 9, col: 4})).toEqual(yellow);
    expect(runtime.snapshot().authoredFormat(dest, {row: 1, col: 5})).toEqual({...red, bold: true});
    expect(runtime.snapshot().cell(dest, {row: 0, col: 4})?.value).toBe("keep");
    expect(runtime.snapshot().cell(dest, {row: 29, col: 4})?.value).toBe("old");
    expect(sheet(runtime).columnGroups).toEqual([group("deep1", 4, 8), group("outline-1", 6, 7), group("outline-2", 6, 6)]);
    expect(sheet(runtime).cells).toHaveLength(7);
    expect(sheet(runtime).cells.filter(cell => cell.row === 0 && cell.col === 5)).toEqual([]);
  });} finally {runtime.dispose();}
});
it.each(["values", "formula"] as const)("%s columns clears stored content beyond the smaller source grid and retains format and metadata", async mode => {
  const runtime = load();
  try {const before = sheet(runtime);
    await history(runtime, command(runtime.snapshot().captureRange(id, columns), undefined, mode), () => {
      expect(runtime.snapshot().cell(dest, {row: 0, col: 4})?.value).toBe("c");
      expect(runtime.snapshot().cell(dest, {row: 1, col: 5})?.value).toBe("hidden");
      expect(runtime.snapshot().cell(dest, {row: 29, col: 4})?.value ?? null).toBeNull();
      expect(runtime.snapshot().authoredFormat(dest, {row: 29, col: 4})).toEqual({...green, italic: true});
      expect(sheet(runtime).columnWidths).toEqual({4: 99}); expect(sheet(runtime).hiddenColumns).toEqual({});
      expect(sheet(runtime).columnGroups).toEqual(before.columnGroups);
    });
  } finally {runtime.dispose();}
});
it("Column widths columns transfers hidden flags only alongside widths", async () => {
  const runtime = load();
  try {const before = sheet(runtime); await history(runtime, command(runtime.snapshot().captureRange(id, columns), area(4, 4, 13, 5), "column-width"), () => {
    expect(sheet(runtime).columnWidths).toEqual({4: 30, 5: 20}); expect(sheet(runtime).hiddenColumns).toEqual({5: true});
    expect(sheet(runtime).columnGroups).toEqual(before.columnGroups); expect(sheet(runtime).cells).toEqual(before.cells);
    expect(sheet(runtime).columnFormats).toEqual(before.columnFormats);
  });} finally {runtime.dispose();}
});
it("Formats rows transfers heights, hidden lanes, fills and shallower outline, recalculating SUBTOTAL in the same commit", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: dest, writes: [
      {row: 19, col: 0, input: "2"}, {row: 20, col: 0, input: "3"}, {row: 21, col: 0, input: "5"}, {row: 22, col: 0, input: "7"},
      {row: 0, col: 29, input: "=SUBTOTAL(109,A20:A23)"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(dest, {row: 0, col: 29})?.value).toEqual({kind: "number", value: 17});
    await history(runtime, command(runtime.snapshot().captureRange(id, rows), area(19, 0, 22, 9)), () => {
      expect(sheet(runtime).rowHeights).toEqual({19: 40, 20: 30}); expect(sheet(runtime).hiddenRows).toEqual({20: true});
      expect(runtime.snapshot().authoredFormat(dest, {row: 19, col: 20})).toEqual(green);
      expect(runtime.snapshot().authoredFormat(dest, {row: 20, col: 20})).toEqual(red);
      expect(sheet(runtime).rowGroups).toEqual([group("rdeep1", 19, 25), group("outline-1", 19, 20), group("outline-2", 23, 24), group("outline-3", 23, 23)]);
      expect(runtime.snapshot().cell(dest, {row: 19, col: 20})?.value).toBe("old-row");
      expect(runtime.snapshot().cell(dest, {row: 0, col: 29})?.value).toEqual({kind: "number", value: 14});
    });
    expect((await runtime.execute({kind: "outline.create", sheetId: dest, axis: "row", start: 32, end: 33, collapsed: false})).status).toBe("committed");
    expect(sheet(runtime).rowGroups).toHaveLength(5);
    expect(sheet(runtime).rowGroups![4]).toEqual(group("outline-4", 32, 33));
  } finally {runtime.dispose();}
});
it.each(["values", "formula"] as const)("%s rows clears content beyond the source columns without changing axis owners", async mode => {
  const runtime = load();
  try {const before = sheet(runtime); await history(runtime, command(runtime.snapshot().captureRange(id, rows), area(19, 0, 22, 9), mode), () => {
    expect(runtime.snapshot().cell(dest, {row: 19, col: 0})?.value).toBe("row4");
    expect(runtime.snapshot().cell(dest, {row: 20, col: 0})?.value).toBe("row5");
    expect(runtime.snapshot().cell(dest, {row: 19, col: 20})?.value ?? null).toBeNull();
    expect(sheet(runtime).rowGroups).toEqual(before.rowGroups); expect(sheet(runtime).rowHeights).toEqual({}); expect(sheet(runtime).hiddenRows).toEqual({});
    expect(sheet(runtime).columnFormats).toEqual(before.columnFormats);
  });} finally {runtime.dispose();}
});
it("Formula translates =C1*2 to =E1*2 and clears the remaining lane", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 2, input: "4"}, {row: 0, col: 3, input: "=C1*2"}]})).status).toBe("committed");
    expect((await runtime.execute(command(runtime.snapshot().captureRange(id, columns), undefined, "formula"))).status).toBe("committed");
    expect(sheet(runtime).cells.find(cell => cell.row === 0 && cell.col === 5)?.data.content).toMatchObject({kind: "formula", formula: "=E1*2"});
    expect(runtime.snapshot().cell(dest, {row: 0, col: 5})?.value).toEqual({kind: "number", value: 8});
    expect(runtime.snapshot().cell(dest, {row: 29, col: 4})?.value ?? null).toBeNull();
  } finally {runtime.dispose();}
});
it.each(["rows", "columns"] as const)("Add and skip blanks keep beyond-content %s cells", async axis => {
  for (const options of [{operation: "add" as const}, {skipBlanks: true}]) {
    const runtime = load();
    try {
      const capture = runtime.snapshot().captureRange(id, axis === "rows" ? rows : columns);
      expect((await runtime.execute(command(capture, axis === "rows" ? area(19, 0, 22, 9) : area(0, 4, 9, 5), "values", options))).status).toBe("committed");
      expect(runtime.snapshot().cell(dest, {row: 29, col: 4})?.value).toBe("old");
      expect(runtime.snapshot().cell(dest, {row: 19, col: 20})?.value).toBe("old-row");
    } finally {runtime.dispose();}
  }
});
it.each(["formats", "values"] as const)("%s tiles C:D into E:H and pastes only once into a nonmultiple E:G", async mode => {
  for (const endCol of [7, 6]) {
    const runtime = load();
    try {
      expect((await runtime.execute(command(runtime.snapshot().captureRange(id, columns), area(0, 4, 39, endCol), mode))).status).toBe("committed");
      if (mode === "formats") {
        expect(sheet(runtime).columnWidths).toEqual(endCol === 7 ? {4: 30, 5: 20, 6: 30, 7: 20} : {4: 30, 5: 20});
        expect(sheet(runtime).hiddenColumns).toEqual(endCol === 7 ? {5: true, 7: true} : {5: true});
      } else {
        expect([4, 5, 6, 7].map(col => runtime.snapshot().cell(dest, {row: 0, col})?.value ?? null)).toEqual(endCol === 7 ? ["c", "d", "c", "d"] : ["c", "d", null, null]);
      }
    } finally {runtime.dispose();}
  }
});
it.each(["formats", "values", "formula"] as const)("%s axis capture refuses an interior start with exact snapshot retention", async mode => {
  const runtime = load();
  try {const before = runtime.snapshot();
    expect(await runtime.execute(command(before.captureRange(id, columns), area(4, 4, 13, 5), mode))).toMatchObject({status: "rejected", code: "invalidRangePaste", message: "Axis paste must start at the worksheet edge."});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it.each(["formats", "column-width"] as const)("%s refuses hiding the last visible column without publication", async mode => {
  const doc = document(); doc.sheets[dest].hiddenColumns = Object.fromEntries(Array.from({length: 30}, (_, col) => [col, col !== 5]));
  const runtime = load(doc);
  try {const before = runtime.snapshot();
    expect(await runtime.execute(command(before.captureRange(id, area(0, 3, 1048575, 3)), area(0, 5, 9, 5), mode))).toMatchObject({status: "rejected", code: "lastVisibleAxisEntry"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("portable Formats carries collapsed outlines identically to ordinary axis paste", async () => {
  const doc = document(); doc.sheets[id].columnGroups = [group("collapsed", 2, 3, true)];
  const runtime = load(doc), ordinary = load(doc);
  try {
    const capture = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, columns)))));
    expect((await runtime.execute(command(capture))).status).toBe("committed");
    expect((await ordinary.execute({kind: "range.paste", source: capture, targetSheetId: dest, targetStart: {row: 0, col: 4}})).status).toBe("committed");
    expect(sheet(runtime).columnGroups).toEqual([group("outline-1", 4, 5, true), group("outline-2", 6, 8), group("outline-3", 6, 7), group("outline-4", 6, 6)]);
    expect(sheet(runtime).columnGroups).toEqual(sheet(ordinary).columnGroups);
    expect(runtime.snapshot().sheet(dest)?.columnGroups).toEqual(ordinary.snapshot().sheet(dest)?.columnGroups);
    expect(sheet(runtime).hiddenColumns).toEqual({5: true});
  } finally {runtime.dispose(); ordinary.dispose();}
});
it("Formats transfers full-height CF and removes destination CF beyond the source grid", async () => {
  const doc = document(); doc.sheets[dest].gridRows = 3000;
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [area(0, 2, 1048575, 2)], condition: {type: "formula", formula: "=TRUE"}, format: {bold: true}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: dest, definition: {ranges: [area(1999, 4)], condition: {type: "formula", formula: "=TRUE"}, format: {italic: true}}})).status).toBe("committed");
    expect((await runtime.execute(command(runtime.snapshot().captureRange(id, columns)))).status).toBe("committed");
    expect(sheet(runtime).conditionalFormats).toHaveLength(1);
    expect(sheet(runtime).conditionalFormats![0].ranges).toEqual([area(0, 4, 1048575, 4)]);
  } finally {runtime.dispose();}
});
it("Formats sheet replaces both axes across the grown grid, leaving content and validation untouched", async () => {
  const runtime = load();
  try {const before = sheet(runtime);
    await history(runtime, command(runtime.snapshot().captureRange(id, area(0, 0, 1048575, 16383)), area(0, 0, 9, 9)), () => {
      expect(sheet(runtime).columnWidths).toEqual({2: 30, 3: 20}); expect(sheet(runtime).hiddenColumns).toEqual({3: true});
      expect(sheet(runtime).rowHeights).toEqual({3: 40, 4: 30}); expect(sheet(runtime).hiddenRows).toEqual({4: true});
      expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 2, format: yellow}, {start: 3, end: 3, format: red}]);
      expect(sheet(runtime).rowFormats).toEqual([{start: 3, end: 3, format: green}, {start: 4, end: 4, format: red}]);
      expect(sheet(runtime).rowGroups).toEqual([group("outline-1", 3, 6), group("outline-2", 3, 4)]);
      expect(sheet(runtime).columnGroups).toEqual([group("outline-3", 2, 3)]);
      expect(runtime.snapshot().cell(dest, {row: 0, col: 4})?.value).toBe("keep");
      expect(runtime.snapshot().cell(dest, {row: 29, col: 4})?.value).toBe("old");
      expect(sheet(runtime).dataValidationRules).toEqual(before.dataValidationRules);
    });
  } finally {runtime.dispose();}
});
it("Formats rows drops automatic row provenance and undo restores it exactly", async () => {
  const runtime = load();
  const detach = runtime.attachRowHeightResolver(() => ({updates: [{sheetId: dest, writes: [{index: 19, size: 88}, {index: 30, size: 80}]}],
    automaticRows: [{sheetId: dest, row: 19, size: 88, baseSize: null}, {sheetId: dest, row: 30, size: 80, baseSize: null}]}));
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: dest, writes: [{row: 19, col: 1, input: "text"}]})).status).toBe("committed"); detach();
    expect(runtime.snapshot().document().results.automaticRows).toHaveLength(2);
    await history(runtime, command(runtime.snapshot().captureRange(id, rows), area(19, 0, 22, 9)), () => {
      expect(runtime.snapshot().document().results.automaticRows).toEqual([{sheetId: dest, row: 30, size: 80, baseSize: null}]);
      expect(sheet(runtime).rowHeights).toEqual({19: 40, 20: 30, 30: 80});
    });
  } finally {detach(); runtime.dispose();}
});
it.each(["rows", "columns"] as const)("Validation %s stays finite and preserves content and all axis metadata", async axis => {
  const runtime = load();
  try {
    const sourceRange = axis === "columns" ? area(1, 2) : area(3, 1);
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [sourceRange], allowBlank: true, invalidBehavior: "warn", condition: {kind: "boolean"}}})).status).toBe("committed");
    const before = sheet(runtime), target = axis === "columns" ? area(0, 4, 9, 5) : area(19, 0, 22, 9);
    expect((await runtime.execute(command(runtime.snapshot().captureRange(id, axis === "columns" ? columns : rows), target, "validation"))).status).toBe("committed");
    expect(sheet(runtime).dataValidationRules).toHaveLength(1);
    expect(sheet(runtime).dataValidationRules![0].ranges).toEqual(axis === "columns" ? [area(1, 4)] : [area(19, 1)]);
    expect(sheet(runtime).cells).toEqual(before.cells); expect(sheet(runtime).columnWidths).toEqual(before.columnWidths);
    expect(sheet(runtime).rowHeights).toEqual(before.rowHeights); expect(sheet(runtime).columnGroups).toEqual(before.columnGroups);
    expect(sheet(runtime).rowGroups).toEqual(before.rowGroups); expect(sheet(runtime).hiddenRows).toEqual(before.hiddenRows);
  } finally {runtime.dispose();}
});
it("Column widths from rows keeps finite width-only behavior, ignoring row height and hidden state", async () => {
  const runtime = load();
  try {const before = sheet(runtime);
    expect((await runtime.execute(command(runtime.snapshot().captureRange(id, rows), area(5, 4, 8, 13), "column-width"))).status).toBe("committed");
    expect(sheet(runtime).columnWidths).toEqual({6: 30, 7: 30}); expect(sheet(runtime).hiddenColumns).toEqual({});
    expect(sheet(runtime).rowHeights).toEqual({}); expect(sheet(runtime).hiddenRows).toEqual({});
    expect(sheet(runtime).cells).toEqual(before.cells); expect(sheet(runtime).columnGroups).toEqual(before.columnGroups);
  } finally {runtime.dispose();}
});
it("axis transpose stays finite and dense; Formats skip blanks leaves axis owners and blanks unchanged", async () => {
  const runtime = load();
  try {
    const capture = runtime.snapshot().captureRange(id, columns), before = sheet(runtime);
    expect((await runtime.execute(command(capture, area(10, 0, 11, 9), "values", {transpose: true}))).status).toBe("committed");
    expect([0, 1].map(col => runtime.snapshot().cell(dest, {row: 10, col})?.value ?? null)).toEqual(["c", null]);
    expect([0, 1].map(col => runtime.snapshot().cell(dest, {row: 11, col})?.value ?? null)).toEqual(["d", "hidden"]);
    expect(runtime.snapshot().cell(dest, {row: 29, col: 4})?.value).toBe("old");
    expect((await runtime.execute(command(capture, undefined, "formats", {skipBlanks: true}))).status).toBe("committed");
    expect(sheet(runtime).columnWidths).toEqual(before.columnWidths); expect(sheet(runtime).hiddenColumns).toEqual({});
    expect(sheet(runtime).columnGroups).toEqual(before.columnGroups);
    expect(runtime.snapshot().authoredFormat(dest, {row: 9, col: 4})).toEqual(green);
    expect(runtime.snapshot().authoredFormat(dest, {row: 0, col: 4})).toEqual(yellow);
  } finally {runtime.dispose();}
});
it("imported axis plus a second source rejects invalidPasteSpecial", async () => {
  const runtime = load();
  try {const before = runtime.snapshot();
    const source = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(before.captureRange(id, columns)))));
    const cmd = command(source);
    if (cmd.kind !== "range.pasteSpecial") throw Error("Expected Paste Special");
    expect(await runtime.execute({...cmd, sources: [source, before.captureRange(id, area(7, 7))]})).toMatchObject({status: "rejected", code: "invalidPasteSpecial"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("whole-lane clearing is charged per stored cell and refuses a small budget beyond the source grid", async () => {
  const source = load(), doc = document();
  doc.sheets[dest].gridRows = 1000; doc.sheets[dest].cells = Array.from({length: 200}, (_, n) => record(100 + n, 4, "old"));
  const runtime = load(doc, {maxMaterializedCells: 100});
  try {const before = runtime.snapshot();
    expect(await runtime.execute(command(source.snapshot().captureRange(id, columns), undefined, "values"))).toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose(); source.dispose();}
});
it("cleared content beyond the source grid participates in destination validation", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: dest, definition: {ranges: [area(29, 4)], allowBlank: false, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["old"]}}}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute(command(before.captureRange(id, columns), undefined, "values"))).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("clearing a table header beyond source grid follows the table rename path", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "table.create", sheetId: dest, name: "Beyond", start: {row: 29, col: 4}, end: {row: 31, col: 5}})).status).toBe("committed");
    expect(runtime.snapshot().tables["table-1"].columns.map(column => column.name)).toEqual(["old", "Column2"]);
    expect((await runtime.execute(command(runtime.snapshot().captureRange(id, columns), undefined, "values"))).status).toBe("committed");
    expect(runtime.snapshot().tables["table-1"].columns.map(column => column.name)).toEqual(["Column1", "Column2"]);
    expect(runtime.snapshot().cell(dest, {row: 29, col: 4})?.value).toBe("Column1");
  } finally {runtime.dispose();}
});
it.each(["values", "formula", "formats"] as const)("%s refuses a Pivot report beyond source grid with snapshot unchanged", async mode => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: dest, anchor: {row: 25, col: 4},
      source: {kind: "range", sheetId: id, range: area(0, 0, 1, 0), fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute(command(before.captureRange(id, columns), undefined, mode))).toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("axis Formats rejects protected destinations even with format permission", async () => {
  const runtime = load();
  try {
    const capture = runtime.snapshot().captureRange(id, columns);
    expect((await runtime.execute({kind: "sheet.protect", sheetId: dest, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true, formatColumns: true}}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute(command(capture))).toMatchObject({status: "rejected", code: "worksheetProtected", message: "Axis paste is unavailable on protected worksheets."});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("axis Formats preserves destination notes, hyperlinks, validation and merges; borders cover the union extent", async () => {
  const doc = document();
  doc.sheets[dest].cells[0].data.note = {author: "A", text: "keep note"};
  doc.sheets[dest].cells[0].data.hyperlink = {kind: "external", target: "https://example.com/keep"};
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.merge", sheetId: dest, range: area(25, 4, 25, 5), mode: "all", coveredContent: "discard"})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: dest, definition: {ranges: [area(0, 4)], allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.borders", sheetId: id, writes: [{row: 1, col: 2, side: "right", style: {color: "#ff0000"}}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.borders", sheetId: dest, writes: [{row: 29, col: 4, side: "right", style: {color: "#00ff00"}}]})).status).toBe("committed");
    const before = sheet(runtime);
    await history(runtime, command(runtime.snapshot().captureRange(id, columns)), () => {
      const after = sheet(runtime);
      expect(after.cells.find(cell => cell.row === 0 && cell.col === 4)?.data).toMatchObject({note: {author: "A", text: "keep note"}, hyperlink: {kind: "external", target: "https://example.com/keep"}});
      expect(after.dataValidationRules).toEqual(before.dataValidationRules); expect(after.dataValidationRules).toHaveLength(1);
      expect(after.merges).toEqual(before.merges); expect(Object.keys(after.merges)).toHaveLength(1);
      expect(Object.keys(after.borderEdges)).toEqual(["v:5:1"]); expect(after.borderEdges["v:5:1"].start?.style.color).toBe("#ff0000");
    });
  } finally {runtime.dispose();}
});
it("Column widths sheet capture restores widths and hiding without row or outline metadata", async () => {
  const runtime = load();
  try {const before = sheet(runtime);
    expect((await runtime.execute(command(runtime.snapshot().captureRange(id, area(0, 0, 1048575, 16383)), area(4, 0, 13, 9), "column-width"))).status).toBe("committed");
    expect(sheet(runtime).columnWidths).toEqual({2: 30, 3: 20}); expect(sheet(runtime).hiddenColumns).toEqual({3: true});
    expect(sheet(runtime).rowHeights).toEqual({}); expect(sheet(runtime).hiddenRows).toEqual({}); expect(sheet(runtime).columnGroups).toEqual(before.columnGroups);
    expect(sheet(runtime).cells).toEqual(before.cells);
  } finally {runtime.dispose();}
});
it("row-lane clearing charges stored cells beyond the source grid", async () => {
  const source = load(), doc = document();
  doc.sheets[dest].gridCols = 1000; doc.sheets[dest].cells = Array.from({length: 200}, (_, n) => record(19, 100 + n, "old"));
  const runtime = load(doc, {maxMaterializedCells: 100});
  try {const before = runtime.snapshot();
    expect(await runtime.execute(command(source.snapshot().captureRange(id, rows), area(19, 0, 22, 9), "formula"))).toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose(); source.dispose();}
});
it("uniform column Formats stores only source format records plus destination-only records using POST axes", async () => {
  const doc = document(); delete doc.sheets[id].rowFormats;
  doc.sheets[id].cells = [record(0, 2, "c", {...yellow, italic: true}), record(1, 3, "d", {...red, bold: true})];
  doc.sheets[dest].cells = [record(29, 4, "old"), record(30, 5, "old2")];
  const runtime = load(doc, {maxMaterializedCells: 200});
  try {
    expect((await runtime.execute(command(runtime.snapshot().captureRange(id, columns)))).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(2);
    expect(sheet(runtime).cells).toHaveLength(4);
    expect(sheet(runtime).cells).toEqual([record(0, 4, "", {...yellow, italic: true}), record(1, 5, "", {...red, bold: true}), record(29, 4, "old"), record(30, 5, "old2")]);
  } finally {runtime.dispose();}
});
it("Values clearing remains sparse on a full-height grid with a small budget", async () => {
  const doc = document(); doc.sheets[id].gridRows = 1048576; doc.sheets[dest].gridRows = 1048576;
  doc.sheets[id].cells = [record(0, 2, "c")]; doc.sheets[dest].cells = [record(1048570, 4, "old")];
  const runtime = load(doc, {maxMaterializedCells: 200, maxCellReads: 500});
  try {
    expect((await runtime.execute(command(runtime.snapshot().captureRange(id, columns), area(0, 4, 1048575, 5), "values"))).status).toBe("committed");
    expect(sheet(runtime).cells).toEqual([record(0, 4, "c")]);
  } finally {runtime.dispose();}
});
it("Values clears beyond-grid content while retaining its note, hyperlink, comment and format", async () => {
  const doc = document(); const old = doc.sheets[dest].cells[1].data;
  old.commentThread = {persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Ada"}],
    comments: [{id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2024-01-01T00:00:00.000Z", text: "thread"}]};
  old.note = {author: "A", text: "note"}; old.hyperlink = {kind: "external", target: "https://example.com/keep"};
  const runtime = load(doc);
  try {
    expect((await runtime.execute(command(runtime.snapshot().captureRange(id, columns), undefined, "values"))).status).toBe("committed");
    expect(sheet(runtime).cells.find(cell => cell.row === 29 && cell.col === 4)?.data).toEqual({content: {kind: "literal", value: null, input: ""},
      format: {...green, italic: true}, note: {author: "A", text: "note"}, hyperlink: {kind: "external", target: "https://example.com/keep"},
      commentThread: {persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Ada"}],
        comments: [{id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2024-01-01T00:00:00.000Z", text: "thread"}]}});
  } finally {runtime.dispose();}
});
it.each([
  {mode: "values", partial: false}, {mode: "values", partial: true},
  {mode: "formula", partial: false}, {mode: "formula", partial: true},
] as const)("$mode whole-lane spill ownership matches ordinary paste (partial=$partial)", async ({mode, partial}) => {
  const doc = document(); doc.sheets[id].cells = partial ? [record(0, 2, "source")] : [];
  doc.sheets[dest].cells = [];
  const runtime = load(doc), ordinary = load(doc);
  try {
    const writes = [{row: 20, col: partial ? 3 : 4, input: partial ? "=SEQUENCE(1,3)" : "=SEQUENCE(3,1)"}];
    for (const target of [runtime, ordinary]) expect((await target.execute({kind: "cells.write", sheetId: dest, writes})).status).toBe("committed");
    expect(runtime.snapshot().cell(dest, {row: partial ? 20 : 22, col: 4})?.value).toEqual({kind: "number", value: partial ? 2 : 3});
    const before = runtime.snapshot(), source = before.captureRange(id, area(0, 2, 1048575, 2));
    const result = await runtime.execute(command(source, area(0, 4, 39, 4), mode));
    const baseline = await ordinary.execute({kind: "range.paste", source, targetSheetId: dest, targetStart: {row: 0, col: 4}});
    if (partial) {
      expect(baseline).toEqual({status: "rejected", code: "invalidRangeCopy", message: "Range copy destination must contain the complete overwritten spill footprint."});
      expect(result).toEqual(baseline); expect(runtime.snapshot()).toBe(before);
    } else {
      expect(result.status).toBe("committed"); expect(baseline.status).toBe("committed");
      expect([20, 21, 22].map(row => runtime.snapshot().cell(dest, {row, col: 4})?.value ?? null)).toEqual([null, null, null]);
      expect(sheet(runtime).cells).toEqual([]);
      if (result.status !== "committed") throw Error(JSON.stringify(result));
      const after = runtime.snapshot().document();
      expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
      expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
    }
  } finally {runtime.dispose(); ordinary.dispose();}
});
it.each(["formats", "values"] as const)("%s rows 4:5 tiles twice into rows 20:23 and once into a nonmultiple with exact history", async mode => {
  for (const endRow of [22, 21]) {
    const runtime = load();
    try {await history(runtime, command(runtime.snapshot().captureRange(id, area(3, 0, 4, 16383)), area(19, 0, endRow, 29), mode), () => {
      if (mode === "formats") {
        expect(sheet(runtime).rowHeights).toEqual(endRow === 22 ? {19: 40, 20: 30, 21: 40, 22: 30} : {19: 40, 20: 30});
        expect(sheet(runtime).hiddenRows).toEqual(endRow === 22 ? {20: true, 22: true} : {20: true});
        expect([19, 20, 21, 22].map(row => runtime.snapshot().authoredFormat(dest, {row, col: 10}))).toEqual(endRow === 22 ? [green, red, green, red] : [green, red, undefined, undefined]);
      } else expect([19, 20, 21, 22].map(row => runtime.snapshot().cell(dest, {row, col: 0})?.value ?? null)).toEqual(endRow === 22 ? ["row4", "row5", "row4", "row5"] : ["row4", "row5", null, null]);
    });} finally {runtime.dispose();}
  }
});
it("Column widths unhides E from visible C while preserving unrelated hidden columns with exact history", async () => {
  const doc = document(); doc.sheets[dest].hiddenColumns = {4: true, 8: true};
  const runtime = load(doc);
  try {await history(runtime, command(runtime.snapshot().captureRange(id, area(0, 2, 1048575, 2)), area(0, 4, 9, 4), "column-width"), () => {
    expect(sheet(runtime).hiddenColumns).toEqual({8: true}); expect(sheet(runtime).columnWidths).toEqual({4: 30});
  });} finally {runtime.dispose();}
});
