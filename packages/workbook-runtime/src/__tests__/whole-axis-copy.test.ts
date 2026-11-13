import {planBlankTransferFormats} from "../features/blank-transfer-formats";
import {capturedFormatSource} from "../features/captured-axis-formats";
import {readRangeCopySource} from "../range-copy-source";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument,
  createWorkbookRangeDocumentImportTask, type WorkbookDocument, type WorkbookRangeCopySource} from "../index";

const id = "sheet-1", other = "sheet-2";
const Y = {bgColor: "#ffff00"}, B = {bgColor: "#0000ff"}, G = {bgColor: "#00ff00"};
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const column = (col: number) => area(0, col, 1048575, col);
const row = (r: number) => area(r, 0, r, 16383);
const record = (r: number, c: number, format?: object, input = "") => ({row: r, col: c,
  data: {content: {kind: "literal" as const, input, value: input || null}, ...(format === undefined ? {} : {format})}});
function document(): WorkbookDocument {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  const doc = JSON.parse(JSON.stringify(runtime.snapshot().document())); runtime.dispose();
  doc.sheets[id].columnFormats = [{start: 2, end: 2, format: Y}];
  doc.sheets[id].rowFormats = [{start: 3, end: 3, format: B}];
  doc.sheets[id].cells = [record(1, 2, undefined, "c2")];
  doc.sheets[other] = {...doc.sheets[id], id: other, name: "Sheet2", cells: []};
  delete doc.sheets[other].columnFormats; delete doc.sheets[other].rowFormats;
  doc.sheetOrder.push(other);
  doc.results.cells[other] = []; doc.results.formulaEvaluations[other] = []; doc.results.filteredRows[other] = {};
  return doc;
}
function load(doc: unknown = document(), calculationLimits = {}) {
  const result = loadWorkbookRuntime(doc, {calculationLimits, resultAgreement: "recompute"}, error => {throw error;});
  if (result.status !== "loaded") throw Error(result.message);
  return result.runtime;
}
type Runtime = ReturnType<typeof load>;
const sheet = (runtime: Runtime, sheetId = id) => runtime.snapshot().document().sheets[sheetId];
const read = (runtime: Runtime, r: number, c: number, sheetId = id) => runtime.snapshot().authoredFormat(sheetId, {row: r, col: c});
const paste = (runtime: Runtime, source: WorkbookRangeCopySource, r = 0, c = 7, sheetId = id) =>
  runtime.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: r, col: c}});

it("K1/16 transfers column runs using POST axes, preserves row crossings, and keeps the grid finite", async () => {
  const runtime = load(document(), {maxMaterializedCells: 1000});
  try {
    const source = runtime.snapshot().captureRange(id, column(2));
    expect(source).toMatchObject({axis: "columns", range: area(0, 2, 99, 2), rows: 100, cols: 1});
    expect((await paste(runtime, source)).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 2, format: Y}, {start: 7, end: 7, format: Y}]);
    expect(sheet(runtime).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2")]);
    expect(runtime.snapshot().cell(id, {row: 1, col: 7})?.value).toBe("c2");
    expect(read(runtime, 9, 7)).toEqual(Y); expect(read(runtime, 3, 7)).toEqual(B); expect(read(runtime, 9, 8)).toBeUndefined();
    expect(sheet(runtime).gridRows).toBe(100);
  } finally {runtime.dispose();}
});

it("K2 refuses an interior axis destination without publishing", async () => {
  const runtime = load();
  try {
    const source = runtime.snapshot().captureRange(id, column(2)), before = runtime.snapshot().document();
    expect(await paste(runtime, source, 4, 9)).toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});

it("K4 carries a row run, keeps its crossing sparse and refuses column B", async () => {
  const runtime = load();
  try {
    const source = runtime.snapshot().captureRange(id, row(3));
    expect(source.axis).toBe("rows");
    expect((await paste(runtime, source, 7, 0)).status).toBe("committed");
    expect(sheet(runtime).rowFormats).toEqual([{start: 3, end: 3, format: B}, {start: 7, end: 7, format: B}]);
    expect(read(runtime, 7, 25)).toEqual(B); expect(read(runtime, 7, 2)).toEqual(B);
    expect(sheet(runtime).cells.filter(cell => cell.row === 7)).toEqual([]);
    const before = runtime.snapshot().document();
    expect(await paste(runtime, source, 7, 1)).toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});

it("K5/15 keeps partial and finite full-height captures on the finite path", async () => {
  const runtime = load();
  try {
    const partial = runtime.snapshot().captureRange(id, area(1, 2, 9, 2));
    expect(partial.axis).toBeUndefined(); expect((await paste(runtime, partial, 1, 12)).status).toBe("committed");
    expect(sheet(runtime).cells.find(cell => cell.row === 2 && cell.col === 12)).toEqual(record(2, 12, Y));
    expect(read(runtime, 10, 12)).toBeUndefined();
    const finite = runtime.snapshot().captureRange(id, area(0, 2, 99, 2));
    expect(finite.axis).toBeUndefined(); expect((await paste(runtime, finite)).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 2, format: Y}]);
    expect(sheet(runtime).cells.filter(cell => cell.col === 7)).toHaveLength(99);
  } finally {runtime.dispose();}
});

it("B6 copies a second column across the same row base without materializing the crossing", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 5, end: 5, format: Y}];
  const runtime = load(doc);
  try {
    expect((await paste(runtime, runtime.snapshot().captureRange(id, column(5)))).status).toBe("committed");
    expect(read(runtime, 9, 7)).toEqual(Y); expect(read(runtime, 3, 7)).toEqual(B); expect(read(runtime, 9, 5)).toEqual(Y);
    expect(sheet(runtime).cells.filter(cell => cell.col === 7)).toEqual([]);
  } finally {runtime.dispose();}
});

it("K6 replaces the destination run and clears old own formats and values without blank records", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 2, end: 2, format: Y}, {start: 7, end: 7, format: G}];
  doc.sheets[id].cells = [record(1, 2, undefined, "c2"), record(2, 7, {bgColor: "#ff0000"}), record(49, 7, undefined, "old")];
  const runtime = load(doc, {maxMaterializedCells: 1000});
  try {
    expect((await paste(runtime, runtime.snapshot().captureRange(id, column(0)))).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 2, format: Y}]);
    expect(read(runtime, 2, 7)).toBeUndefined(); expect(read(runtime, 9, 7)).toBeUndefined();
    expect(runtime.snapshot().cell(id, {row: 49, col: 7})).toBeUndefined();
    expect(sheet(runtime).cells.filter(cell => cell.col === 7)).toEqual([]);
  } finally {runtime.dispose();}
});

it("K6x clears union-grid validation and conditional-format coverage while retaining adjacent coverage", async () => {
  const doc = document(); doc.sheets[other].gridRows = 200; doc.sheets[other].cells = [record(149, 7, undefined, "old")];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: other, definition: {ranges: [area(149, 7, 159, 7)],
      allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["old"]}}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.borders", sheetId: other, writes: [
      {row: 149, col: 7, side: "right", style: {color: "#ff0000"}},
      {row: 149, col: 8, side: "left", style: {color: "#0000ff"}},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: other, definition: {
      ranges: [area(149, 7, 159, 8)], condition: {type: "text", operator: "contains", value: "old"}, format: G}})).status).toBe("committed");
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {
      ranges: [area(1, 2, 4, 2)], condition: {type: "text", operator: "contains", value: "c2"}, format: Y}})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const result = await paste(runtime, runtime.snapshot().captureRange(id, column(2)), 0, 7, other);
    expect(result.status).toBe("committed");
    expect(sheet(runtime, other).conditionalFormats?.map(({ranges, condition, format}) => ({ranges, condition, format}))).toEqual([
      {ranges: [area(149, 8, 159, 8)], condition: {type: "text", operator: "contains", value: "old"}, format: G},
      {ranges: [area(1, 7, 4, 7)], condition: {type: "text", operator: "contains", value: "c2"}, format: Y},
    ]);
    const after = runtime.snapshot().document(), reloaded = load(JSON.parse(JSON.stringify(after)));
    try {expect(reloaded.snapshot().document()).toEqual(after);} finally {reloaded.dispose();}
    if (result.status !== "committed") throw Error("Expected paste");
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    expect(Object.keys(sheet(runtime, other).borderEdges)).toEqual(["v:8:149"]);
    expect(Object.keys(sheet(runtime, other).borderEdges["v:8:149"])).toEqual(["end"]);
    expect(sheet(runtime, other).borderEdges["v:8:149"]).toMatchObject({end: {style: {color: "#0000ff"}}});
    expect(runtime.snapshot().cell(other, {row: 149, col: 7})).toBeUndefined();
    expect(sheet(runtime, other).dataValidationRules).toEqual([]); expect(sheet(runtime, other).gridRows).toBe(200);
    expect(sheet(runtime, other).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2"), record(3, 7, B)]);
  } finally {runtime.dispose();}
});

it("K7 preserves an own format even when equal to the transferred column", async () => {
  const doc = document(); delete doc.sheets[id].columnFormats;
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.formatRanges", sheetId: id, ranges: [column(2)], format: Y})).status).toBe("committed");
    expect(sheet(runtime).cells.find(cell => cell.row === 3 && cell.col === 2)).toEqual(record(3, 2, Y));
    expect((await paste(runtime, runtime.snapshot().captureRange(id, column(2)))).status).toBe("committed");
    expect(sheet(runtime).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2"), record(3, 7, Y)]);
    expect(read(runtime, 3, 7)).toEqual(Y);
  } finally {runtime.dispose();}
});

it("K9/21 carries source row crossings across sheets with exact undo and redo", async () => {
  const runtime = load();
  try {
    const before = runtime.snapshot().document(), source = runtime.snapshot().captureRange(id, column(2));
    const result = await paste(runtime, source, 0, 7, other);
    expect(result.status).toBe("committed");
    expect(sheet(runtime, other).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2"), record(3, 7, B)]);
    expect(read(runtime, 3, 7, other)).toEqual(B); expect(read(runtime, 9, 7, other)).toEqual(Y);
    const after = runtime.snapshot().document();
    if (result.status !== "committed") throw Error("Expected paste");
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("K9b partitions destination row runs and masks green with source yellow", async () => {
  const doc = document(); doc.sheets[other].rowFormats = [{start: 5, end: 5, format: G}];
  const runtime = load(doc);
  try {
    expect((await paste(runtime, runtime.snapshot().captureRange(id, column(2)), 0, 7, other)).status).toBe("committed");
    expect(sheet(runtime, other).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2"), record(3, 7, B), record(5, 7, Y)]);
    expect(read(runtime, 5, 7, other)).toEqual(Y); expect(read(runtime, 5, 6, other)).toEqual(G);
  } finally {runtime.dispose();}
});

it("K9c carries explicit-default row runs and keeps equal same-sheet crossings sparse", async () => {
  const doc = document(); doc.sheets[id].rowFormats = [{start: 3, end: 3, format: B}, {start: 5, end: 5, format: {}}];
  const runtime = load(doc);
  try {
    const source = runtime.snapshot().captureRange(id, column(2));
    expect((await paste(runtime, source, 0, 7, other)).status).toBe("committed");
    expect(sheet(runtime, other).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2"), record(3, 7, B), record(5, 7, {})]);
    expect(read(runtime, 5, 7, other)).toEqual({});
    expect((await paste(runtime, source)).status).toBe("committed");
    expect(sheet(runtime).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2")]);
    expect(read(runtime, 5, 7)).toEqual({});
  } finally {runtime.dispose();}
});

it("K9d partitions beyond the grid and grows only for written records with the existing explicit-format used-range contract", async () => {
  const doc = document(); doc.sheets[id].rowFormats = [{start: 3, end: 3, format: B}, {start: 500, end: 500, format: B}];
  const runtime = load(doc);
  try {
    expect((await paste(runtime, runtime.snapshot().captureRange(id, column(2)), 0, 7, other)).status).toBe("committed");
    expect(sheet(runtime, other).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2"), record(3, 7, B), record(500, 7, B)]);
    expect(sheet(runtime, other).gridRows).toBe(501); expect(read(runtime, 500, 7, other)).toEqual(B);
    expect(runtime.snapshot().usedRange(other)).toEqual(area(1, 7, 500, 7));
  } finally {runtime.dispose();}
});

it("K8 exports axis intent and full cross-axis context, and validates both document decoders", async () => {
  const runtime = load(), destination = load();
  try {
    const exported = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, column(2)))));
    expect(exported.axis).toBe("columns"); expect(exported.axisFormats.rowFormats).toEqual([{start: 3, end: 3, format: B}]);
    const imported = importWorkbookRangeDocument(exported);
    expect((await paste(destination, imported, 0, 7, other)).status).toBe("committed");
    expect(sheet(destination, other).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2"), record(3, 7, B)]);
    expect(read(destination, 9, 7, other)).toEqual(Y); expect(read(destination, 3, 7, other)).toEqual(B);
    const before = destination.snapshot().document();
    expect(await paste(destination, imported, 4, 7, other)).toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(destination.snapshot().document()).toEqual(before);
    expect(createWorkbookRangeDocumentImportTask(exported).finish().axis).toBe("columns");
    for (const invalid of [{...exported, axis: "unknown"}, {...exported, range: area(0, 2, 98, 2)},
      {...exported, axisFormats: {rowFormats: [{start: 1048576, end: 1048576, format: B}]}}]) {
      expect(() => importWorkbookRangeDocument(invalid)).toThrow(TypeError);
      expect(() => createWorkbookRangeDocumentImportTask(invalid).finish()).toThrow(TypeError);
    }
  } finally {runtime.dispose(); destination.dispose();}
});

it("17 skips equal rectangles in a 50000-row grid and precharges differing rectangles", async () => {
  const doc = document(); doc.sheets[id].gridRows = 50000;
  doc.sheets[id].cells = [record(1, 2, undefined, "c2"), record(10, 2, undefined, "eleven"), record(49999, 2, undefined, "last")];
  const runtime = load(doc, {maxMaterializedCells: 1000});
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(1, 7, 4, 7)],
      allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["c2"]}}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(1, 8, 4, 8)],
      allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["c2"]}}}})).status).toBe("committed");
    expect((await paste(runtime, runtime.snapshot().captureRange(id, column(2)))).status).toBe("committed");
    expect(sheet(runtime).dataValidationRules).toHaveLength(1);
    expect(sheet(runtime).dataValidationRules?.[0].ranges).toEqual([area(1, 8, 4, 8)]);
    expect(sheet(runtime).cells.filter(cell => cell.col === 7)).toEqual([record(1, 7, undefined, "c2"), record(10, 7, undefined, "eleven"), record(49999, 7, undefined, "last")]);
  } finally {runtime.dispose();}
  const crossing = document(); crossing.sheets[id].rowFormats = [{start: 10, end: 2009, format: B}];
  for (const limit of [1000, 5000]) {
    const limited = load(crossing, {maxMaterializedCells: limit});
    try {
      const source = limited.snapshot().captureRange(id, column(2)), before = limited.snapshot().document();
      const result = await paste(limited, source, 0, 7, other);
      if (limit === 1000) {
        expect(result).toMatchObject({status: "rejected", code: "calculationLimit"}); expect(limited.snapshot().document()).toEqual(before);
      } else {
        expect(result.status).toBe("committed");
        const cells = sheet(limited, other).cells.filter(cell => cell.col === 7).sort((a, b) => a.row - b.row);
        expect(cells).toHaveLength(2001); expect(cells[0]).toEqual(record(1, 7, undefined, "c2"));
        expect(cells.slice(1).map(cell => cell.data.format)).toEqual(Array(2000).fill(B));
        expect(cells[1]).toEqual(record(10, 7, B)); expect(cells[2000]).toEqual(record(2009, 7, B));
      }
    } finally {limited.dispose();}
  }
});

it("18 refuses any protected axis destination even with formatCells permission and an unlocked lane", async () => {
  const doc = document(); doc.sheets[id].protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}};
  doc.sheets[id].columnFormats = [{start: 2, end: 2, format: Y}, {start: 7, end: 7, format: {locked: false}}];
  const runtime = load(doc);
  try {
    const source = runtime.snapshot().captureRange(id, column(2)), before = runtime.snapshot().document();
    expect(await paste(runtime, source)).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});

it("20 pins axis Paste Special Formats and refuses insertCells and pasteRegions for axis tokens", async () => {
  const runtime = load();
  try {
    const source = runtime.snapshot().captureRange(id, column(2));
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: area(0, 7, 99, 7),
      options: {mode: "formats", operation: "none", skipBlanks: false, transpose: false}})).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 2, format: Y}, {start: 7, end: 7, format: Y}]);
    expect(sheet(runtime).cells).toHaveLength(1);
    expect(runtime.snapshot().cell(id, {row: 1, col: 2})?.value).toBe("c2");
    expect(runtime.snapshot().cell(id, {row: 1, col: 7})?.value ?? null).toBeNull();
    const before = runtime.snapshot().document();
    expect(await runtime.execute({kind: "range.paste", source, targetSheetId: id, targetStart: {row: 0, col: 7},
      targetPlacement: {kind: "insertCells", shift: "down"}})).toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(await runtime.execute({kind: "range.pasteRegions", sources: [source], targetSheetId: id, targetStart: {row: 0, col: 7}}))
      .toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});

it("whole-sheet copy replaces both catalogs and same-sheet paste onto itself is unchanged", async () => {
  const runtime = load();
  try {
    const source = runtime.snapshot().captureRange(id, area(0, 0, 1048575, 16383));
    expect(source.axis).toBe("sheet");
    const before = runtime.snapshot();
    expect((await paste(runtime, source, 0, 0)).status).toBe("unchanged"); expect(runtime.snapshot()).toBe(before);
    expect((await paste(runtime, source, 0, 0, other)).status).toBe("committed");
    expect(sheet(runtime, other).rowFormats).toEqual([{start: 3, end: 3, format: B}]);
    expect(sheet(runtime, other).columnFormats).toEqual([{start: 2, end: 2, format: Y}]);
    expect(sheet(runtime, other).cells).toEqual([record(1, 2, undefined, "c2")]);
    const post = runtime.snapshot().document();
    expect(await paste(runtime, source, 0, 1, other)).toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(runtime.snapshot().document()).toEqual(post);
  } finally {runtime.dispose();}
});

it("19 refuses a Pivot report geometrically before enumerating an axis footprint", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
      {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "7"},
      {row: 2, col: 0, input: "B"}, {row: 2, col: 1, input: "8"},
      {row: 3, col: 0, input: "C"}, {row: 3, col: 1, input: "9"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", sheetId: id, name: "Report", anchor: {row: 1, col: 9},
      source: {kind: "range", sheetId: id, range: area(0, 0, 3, 1), fieldIds: ["group", "amount"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    expect(runtime.snapshot().pivotReports().map(report => report.range)).toEqual([area(1, 9, 5, 10)]);
    const source = runtime.snapshot().captureRange(id, column(2)), before = runtime.snapshot();
    expect(await paste(runtime, source, 0, 9)).toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("row and sheet documents retain worksheet-length context and reject mismatched spans", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 2, end: 2, format: Y}, {start: 500, end: 500, format: G}];
  const runtime = load(doc);
  try {
    for (const [range, axis] of [[row(3), "rows"], [area(0, 0, 1048575, 16383), "sheet"]] as const) {
      const exported = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range))));
      expect(exported.axis).toBe(axis);
      expect(exported.axisFormats.columnFormats).toEqual([{start: 2, end: 2, format: Y}, {start: 500, end: 500, format: G}]);
      expect(importWorkbookRangeDocument(exported).axis).toBe(axis);
      expect(() => importWorkbookRangeDocument({...exported, range: {...exported.range, end: {...exported.range.end, col: 24}}})).toThrow(TypeError);
      expect(() => importWorkbookRangeDocument({...exported, axisFormats: {columnFormats: [{start: 16384, end: 16384, format: Y}]}})).toThrow(TypeError);
    }
  } finally {runtime.dispose();}
});

it("replaces just the selected run lanes, keeps cross axes and transfers column dimensions, and charges run work", async () => {
  const doc = document(); doc.sheets[id].columnFormats = [{start: 2, end: 2, format: Y}, {start: 6, end: 9, format: G}];
  doc.sheets[id].columnWidths = {2: 90, 7: 140}; doc.sheets[id].rowHeights = {3: 30};
  const runtime = load(doc);
  try {
    expect((await paste(runtime, runtime.snapshot().captureRange(id, column(2)))).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 2, format: Y}, {start: 6, end: 6, format: G},
      {start: 7, end: 7, format: Y}, {start: 8, end: 9, format: G}]);
    expect(sheet(runtime).rowFormats).toEqual([{start: 3, end: 3, format: B}]);
    expect(sheet(runtime).columnWidths).toEqual({2: 90, 7: 90}); expect(sheet(runtime).rowHeights).toEqual({3: 30});
  } finally {runtime.dispose();}
  const rich = load(), limited = load(document(), {maxExpressionSteps: 5});
  try {
    const source = rich.snapshot().captureRange(id, column(2)), before = limited.snapshot();
    expect(await paste(limited, source)).toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(limited.snapshot()).toBe(before);
  } finally {rich.dispose(); limited.dispose();}
});


it("17 precharges an entire differing rectangle before yielding its first blank record", () => {
  const doc = document(); doc.sheets[id].rowFormats = [{start: 10, end: 2009, format: B}];
  const runtime = load(doc);
  try {
    const source = capturedFormatSource(readRangeCopySource(runtime.snapshot().captureRange(id, column(2))));
    const budget = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1000}));
    const plan = planBlankTransferFormats(source, {...source, rowFormats: undefined, columnFormats: [{start: 7, end: 7, format: Y}]},
      {topLeft: {row: 0, col: 2}, bottomRight: {row: 1048575, col: 2}},
      {topLeft: {row: 0, col: 7}, bottomRight: {row: 1048575, col: 7}}, budget);
    const before = runtime.snapshot();
    expect(() => plan.next()).toThrow("maxMaterializedCells");
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("H keeps same-sheet self paste unchanged including captured rules and borders", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(1, 2)], allowBlank: true,
      invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["c2", "edited"]}}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.borders", sheetId: id, writes: [{row: 1, col: 2, side: "right", style: {color: "#ff0000"}}]})).status).toBe("committed");
    const source = runtime.snapshot().captureRange(id, column(2)), before = runtime.snapshot();
    expect((await paste(runtime, source, 0, 2)).status).toBe("unchanged"); expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 2, input: "edited"}]})).status).toBe("committed");
    expect((await paste(runtime, source, 0, 2)).status).toBe("committed");
    expect(runtime.snapshot().cell(id, {row: 1, col: 2})?.value).toBe("c2");
  } finally {runtime.dispose();}
});


it.each([
  ["columns", column(2), 0, 2, 100, 26, 10, 26],
  ["rows", row(3), 3, 0, 100, 26, 100, 10],
  ["sheet", area(0, 0, 1048575, 16383), 0, 0, 100, 26, 10, 10],
] as const)("imports detached %s at original coordinates with matching sheet ID and grows the grid", async (axis, range, r, c, rows, cols, targetRows, targetCols) => {
  const source = createWorkbookRuntime({rows, cols}, () => {}), destination = createWorkbookRuntime({rows: targetRows, cols: targetCols}, () => {});
  try {
    const exported = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(source.snapshot().captureRange(id, range))));
    expect(exported.axis).toBe(axis);
    const before = destination.snapshot().document();
    const result = await paste(destination, importWorkbookRangeDocument(exported), r, c);
    expect(result.status).toBe("committed");
    expect(sheet(destination)).toMatchObject({gridRows: 100, gridCols: 26, cells: []});
    const after = destination.snapshot().document();
    if (result.status !== "committed") throw Error("Expected imported paste");
    await destination.restore(result.commit.history, "undo"); expect(destination.snapshot().document()).toEqual(before);
    await destination.restore(result.commit.history, "redo"); expect(destination.snapshot().document()).toEqual(after);
  } finally {source.dispose(); destination.dispose();}
});

it("carries an explicit-default source row run as a destination row run", async () => {
  const doc = document(); doc.sheets[id].rowFormats = [{start: 3, end: 3, format: {}}];
  doc.sheets[other].rowFormats = [{start: 7, end: 7, format: B}];
  const runtime = load(doc);
  try {
    expect((await paste(runtime, runtime.snapshot().captureRange(id, row(3)), 7, 0, other)).status).toBe("committed");
    expect(sheet(runtime, other).rowFormats).toEqual([{start: 7, end: 7, format: {}}]);
    expect(sheet(runtime, other).cells).toEqual([]);
    expect(read(runtime, 7, 2, other)).toEqual({});
  } finally {runtime.dispose();}
});
