import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import type {CellRange} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from "../index";
import {strictReload} from "./helpers/strict-reload";
const sheetId = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col): CellRange => ({start: {row, col}, end: {row: endRow, col: endCol}});
const row = (index: number, end = index) => area(index, 0, end, 16383);
const column = (index: number) => area(0, index, 1048575, index);
const wholeSheet = area(0, 0, 1048575, 16383);
function fixture(): WorkbookDocument {
  const seed = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  const doc: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  doc.sheets[sheetId].columnFormats = [{start: 2, end: 2, format: {bgColor: "#FFFF00", bold: true}}];
  return doc;
}
function load(doc = fixture(), calculationLimits = {}) {
  const result = loadWorkbookRuntime(doc, {resultAgreement: "recompute", calculationLimits}, error => {throw error;});
  if (result.status !== "loaded") throw Error(result.message); return result.runtime;
}
it("A3 clears a whole row sparsely against post-command axes with exact undo and redo", async () => {
  const runtime = load(), before = runtime.snapshot().document();
  try {
    const result = await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(4)]});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot(), saved = after.document();
    expect(saved.sheets[sheetId].rowFormats).toEqual([{start: 4, end: 4, format: {}}]);
    expect(saved.sheets[sheetId].cells).toEqual([]);
    expect([2, 3].map(col => after.authoredFormat(sheetId, {row: 4, col}))).toEqual([{}, {}]);
    expect(after.authoredFormat(sheetId, {row: 5, col: 2})).toEqual({bgColor: "#ffff00", bold: true});
    expect([saved.sheets[sheetId].gridRows, saved.sheets[sheetId].gridCols]).toEqual([100, 26]);
    strictReload(runtime, {});
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(saved);
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(4)]})).status).toBe("unchanged");
  } finally {runtime.dispose();}
});
it("removes whole-row coverage without columns and preserves unrelated explicit defaults", async () => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 4, end: 4, format: {bgColor: "#0000FF"}}, {start: 8, end: 8, format: {}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(4)]})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].rowFormats).toEqual([{start: 8, end: 8, format: {}}]);
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(8)]})).status).toBe("committed");
    expect(Object.hasOwn(runtime.snapshot().document().sheets[sheetId], "rowFormats")).toBe(false);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
  } finally {runtime.dispose();}
});
it("B1 materializes all row intersections beyond the grid with exact undo and redo", async () => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 6, end: 6, format: {bgColor: "#0000FF"}}, {start: 500, end: 500, format: {bold: true}}];
  const runtime = load(doc), before = runtime.snapshot().document();
  try {
    const result = await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(2)]});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected commit");
    const snapshot = runtime.snapshot(), post = snapshot.document(), sheet = post.sheets[sheetId];
    strictReload(runtime, {});
    expect(sheet.cells).toEqual([
      {row: 500, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
      {row: 6, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
    ]);
    expect([sheet.gridRows, sheet.gridCols]).toEqual([501, 26]);
    expect(snapshot.authoredFormat(sheetId, {row: 500, col: 2})).toEqual({});
    expect(snapshot.authoredFormat(sheetId, {row: 500, col: 3})).toEqual({bold: true});
    expect(Object.hasOwn(sheet, "columnFormats")).toBe(false);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(post);
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(2)]})).status).toBe("unchanged");
  } finally {runtime.dispose();}
});
it("clears a column beyond gridCols at in-grid row intersections", async () => {
  const doc = fixture();
  doc.sheets[sheetId].columnFormats = [{start: 40, end: 40, format: {italic: true}}];
  doc.sheets[sheetId].rowFormats = [{start: 4, end: 4, format: {bgColor: "#0000FF"}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(40)]})).status).toBe("committed");
    const snapshot = runtime.snapshot(), sheet = snapshot.document().sheets[sheetId];
    expect(sheet.cells).toEqual([{row: 4, col: 40, data: {content: {kind: "literal", input: "", value: null}, format: {}}}]);
    expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 41]);
    expect(Object.hasOwn(sheet, "columnFormats")).toBe(false);
    expect(snapshot.authoredFormat(sheetId, {row: 4, col: 3})).toEqual({bgColor: "#0000ff"});
    strictReload(runtime, {});
  } finally {runtime.dispose();}
});
it("clears an intersection beyond both grid dimensions with exact undo and redo", async () => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 500, end: 500, format: {bold: true}}];
  const runtime = load(doc), before = runtime.snapshot().document();
  try {
    const result = await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(40)]});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected commit");
    const snapshot = runtime.snapshot(), post = snapshot.document(), sheet = post.sheets[sheetId];
    expect(sheet.cells).toEqual([{row: 500, col: 40, data: {content: {kind: "literal", input: "", value: null}, format: {}}}]);
    expect([sheet.gridRows, sheet.gridCols]).toEqual([501, 41]);
    expect(snapshot.authoredFormat(sheetId, {row: 500, col: 40})).toEqual({});
    expect(snapshot.authoredFormat(sheetId, {row: 500, col: 39})).toEqual({bold: true});
    strictReload(runtime, {});
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(post);
  } finally {runtime.dispose();}
});
it("Clear All removes C2 and settles row intersections beyond the grid", async () => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 6, end: 6, format: {bgColor: "#0000FF"}}, {start: 500, end: 500, format: {bold: true}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "c2"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.clearAll", sheetId, ranges: [column(2)]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 2})).toBeUndefined();
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(sheet.cells).toEqual([
      {row: 500, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
      {row: 6, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
    ]);
    expect([sheet.gridRows, sheet.gridCols]).toEqual([501, 26]);
    strictReload(runtime, {});
  } finally {runtime.dispose();}
});
it("settles two whole-axis areas against POST axes without growth", async () => {
  const doc = fixture(); doc.sheets[sheetId].columnFormats = [{start: 2, end: 2, format: {bgColor: "#FFFF00"}}];
  doc.sheets[sheetId].rowFormats = [{start: 500, end: 500, format: {bold: true}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(500), column(2)]})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(Object.hasOwn(sheet, "columnFormats")).toBe(false); expect(Object.hasOwn(sheet, "rowFormats")).toBe(false);
    expect(sheet.cells).toEqual([]); expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]);
    strictReload(runtime, {});
  } finally {runtime.dispose();}
});
it("protects a beyond-grid row intersection when clearing a whole column", async () => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 500, end: 500, format: {locked: false}}];
  doc.sheets[sheetId].protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}};
  const runtime = load(doc), before = runtime.snapshot();
  try {
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(2)]}))
      .toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("permits a protected beyond-grid row intersection without protection metadata", async () => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 500, end: 500, format: {bold: true}}];
  doc.sheets[sheetId].protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}};
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(2)]})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(sheet.cells).toEqual([{row: 500, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}}]);
    expect([sheet.gridRows, sheet.gridCols]).toEqual([501, 26]);
  } finally {runtime.dispose();}
});
it.each([false, true])("extends named-formula caller bindings through whole-column Clear growth (captured=%s)", async captured => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 6, end: 6, format: {bgColor: "#0000FF"}}, {start: 500, end: 500, format: {bold: true}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "name.setFormula", name: "Value", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=$A$1"})).status).toBe("committed");
    if (captured) {
      // Capture historical caller bindings while restoring the original axes.
      // Structural deletion retains the grid growth from the insertion.
      expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 50, count: 1})).status).toBe("committed");
      expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 50, count: 1})).status).toBe("committed");
      expect(runtime.snapshot().document().sheets[sheetId].gridRows).toBe(101);
    }
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(2)]})).status).toBe("committed");
    strictReload(runtime, {});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 500, col: 3, input: "=Value"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 500, col: 3})?.value).toEqual({kind: "number", value: 7});
  } finally {runtime.dispose();}
});
it("precharges a tall outside-grid intersection before materialization", async () => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 0, end: 999, format: {bold: true}}];
  const runtime = load(doc, {maxMaterializedCells: 2000}), before = runtime.snapshot();
  try {
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(2)]}))
      .toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("commits a bounded row intersection within the materialization budget", async () => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 0, end: 99, format: {bold: true}}];
  const runtime = load(doc, {maxMaterializedCells: 2000});
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(2)]})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(sheet.cells).toHaveLength(100);
    expect([...sheet.cells].sort((a, b) => a.row - b.row).map(cell => [cell.row, cell.col, cell.data])).toEqual(Array.from({length: 100}, (_, row) =>
      [row, 2, {content: {kind: "literal", input: "", value: null}, format: {}}]));
    expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]);
  } finally {runtime.dispose();}
});
it("A4 drops own formats and preserves value-only cells after removing a column run", async () => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "c3"}, {row: 4, col: 2, input: "c5"}]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 2, format: {bgColor: "#FF0000"}}]});
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(2)]})).status).toBe("committed");
    const snapshot = runtime.snapshot(), sheet = snapshot.document().sheets[sheetId];
    expect([2, 4, 9].map(row => snapshot.authoredFormat(sheetId, {row, col: 2}))).toEqual([undefined, undefined, undefined]);
    expect(sheet.cells).toHaveLength(2);
    expect(sheet.cells.map(cell => [cell.row, cell.data.content, cell.data.format])).toEqual([
      [2, {kind: "literal", input: "c3", value: "c3", source: {kind: "text"}}, undefined], [4, {kind: "literal", input: "c5", value: "c5", source: {kind: "text"}}, undefined],
    ]);
    expect(Object.hasOwn(sheet, "columnFormats")).toBe(false);
  } finally {runtime.dispose();}
});
it("B4b select-all removes both axis catalogs and own formats", async () => {
  const doc = fixture(); doc.sheets[sheetId].rowFormats = [{start: 6, end: 6, format: {bgColor: "#0000FF"}}];
  const runtime = load(doc);
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 3, input: "d2"}]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 3, format: {bgColor: "#FF0000"}}]});
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [wholeSheet]})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(Object.hasOwn(sheet, "rowFormats")).toBe(false); expect(Object.hasOwn(sheet, "columnFormats")).toBe(false);
    expect(sheet.cells).toHaveLength(1); expect(sheet.cells[0].data.format).toBeUndefined();
    expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]);
  } finally {runtime.dispose();}
});
it("Clear All passes clipped ranges to content and removes the whole column format", async () => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "c2"}]});
    expect((await runtime.execute({kind: "cells.clearAll", sheetId, ranges: [column(2)]})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(sheet.cells).toEqual([]); expect(Object.hasOwn(sheet, "columnFormats")).toBe(false);
    expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]); strictReload(runtime, {});
  } finally {runtime.dispose();}
});
it("does not infer whole axes from finite-grid ranges", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [area(0, 2, 99, 2)]})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(sheet.columnFormats).toEqual([{start: 2, end: 2, format: {bgColor: "#ffff00", bold: true}}]);
    expect(sheet.cells).toHaveLength(100);
    expect(sheet.cells.map(cell => cell.data.format)).toEqual(Array(100).fill({}));
  } finally {runtime.dispose();}
});
it.each(["cells.clearFormatting", "cells.clearAll"] as const)("matches finite-grid authored formats for %s across rows, columns, mixed areas and sheet", async kind => {
  const doc = fixture(); doc.sheets[sheetId].columnFormats = [{start: 2, end: 2, format: {bgColor: "#FFFF00"}}, {start: 4, end: 4, format: {bold: true}}];
  doc.sheets[sheetId].rowFormats = [{start: 2, end: 2, format: {bgColor: "#0000FF"}}, {start: 6, end: 6, format: {}}];
  doc.sheets[sheetId].cells = [{row: 2, col: 2, data: {content: {kind: "literal", input: "x", value: "x"}, format: {italic: true}}},
    {row: 3, col: 4, data: {content: {kind: "literal", input: "v", value: "v"}}}];
  const scenarios = [
    {sentinel: [row(2, 3)], finite: [area(2, 0, 3, 25)]},
    {sentinel: [column(2)], finite: [area(0, 2, 99, 2)]},
    {sentinel: [row(3), column(4)], finite: [area(3, 0, 3, 25), area(0, 4, 99, 4)]},
    {sentinel: [wholeSheet], finite: [area(0, 0, 99, 25)]},
  ];
  expect(scenarios).toHaveLength(4);
  for (const {sentinel, finite} of scenarios) {
    const left = load(doc), right = load(doc);
    try {
      expect((await left.execute({kind, sheetId, ranges: sentinel})).status).toBe("committed");
      expect((await right.execute({kind, sheetId, ranges: finite})).status).toBe("committed");
      const actual = [], expected = [];
      for (let row = 0; row < 100; row++) for (let col = 0; col < 26; col++) {
        // {} axis coverage and absent metadata both author the default format.
        actual.push(left.snapshot().authoredFormat(sheetId, {row, col}) ?? {});
        expected.push(right.snapshot().authoredFormat(sheetId, {row, col}) ?? {});
      }
      expect(actual).toHaveLength(2600); expect(expected).toHaveLength(2600); expect(actual).toEqual(expected);
      strictReload(left, {}); strictReload(right, {});
    } finally {left.dispose(); right.dispose();}
  }
});
it.each(["column", "row", "whole-sheet"] as const)("protects removed %s protection runs including beyond the grid", async axis => {
  const doc = fixture(), sheet = doc.sheets[sheetId];
  delete sheet.columnFormats;
  if (axis === "whole-sheet") sheet.columnFormats = [{start: 30, end: 30, format: {locked: false}}];
  else if (axis === "column") sheet.columnFormats = [{start: 12, end: 12, format: {locked: false}}];
  else sheet.rowFormats = [{start: 500, end: 500, format: {locked: false}}];
  sheet.protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}};
  const runtime = load(doc), before = runtime.snapshot();
  try {
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [axis === "whole-sheet" ? wholeSheet : axis === "column" ? column(12) : row(500)]}))
      .toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
  } finally {runtime.dispose();}
});
it("accepts out-of-grid whole rows without growth, rejects ordinary out-of-grid coordinates", async () => {
  const doc = fixture(); doc.sheets[sheetId].rowFormats = [{start: 500, end: 500, format: {bold: true}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(500)]})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(sheet.rowFormats).toEqual([{start: 500, end: 500, format: {}}]); expect(sheet.cells).toEqual([]);
    expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]);
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [area(100, 2)]})).toMatchObject({status: "rejected", code: "invalidRangeClear"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it.each([true, false])("rejects axis budget exhaustion atomically with columns=%s", async columns => {
  const doc = fixture(); if (!columns) delete doc.sheets[sheetId].columnFormats; doc.sheets[sheetId].rowFormats = [{start: 500, end: 500, format: {bold: true}}, {start: 502, end: 502, format: {italic: true}}];
  const runtime = load(doc, {maxExpressionSteps: 4}), before = runtime.snapshot();
  try {
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(500, 502)]})).toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("decodes one explicit-default row but rejects default columns and adjacent default rows", () => {
  const doc = fixture(); doc.sheets[sheetId].rowFormats = [{start: 4, end: 4, format: {}}];
  const runtime = load(doc);
  try {expect(runtime.snapshot().document().sheets[sheetId].rowFormats).toEqual([{start: 4, end: 4, format: {}}]);} finally {runtime.dispose();}
  doc.sheets[sheetId].rowFormats.push({start: 5, end: 5, format: {}});
  expect(loadWorkbookRuntime(doc, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  delete doc.sheets[sheetId].rowFormats; doc.sheets[sheetId].columnFormats = [{start: 2, end: 2, format: {}}];
  expect(loadWorkbookRuntime(doc, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
});
it.each([
  {operation: "insert" as const, index: 5, runs: [{start: 4, end: 5, format: {}}], formats: [{}, {}]},
  {operation: "insert" as const, index: 4, runs: [{start: 5, end: 5, format: {}}], formats: [{bgColor: "#ffff00", bold: true}, {}]},
  {operation: "delete" as const, index: 4, runs: undefined, formats: [{bgColor: "#ffff00", bold: true}, {bgColor: "#ffff00", bold: true}]},
])("projects explicit-default rows through $operation at $index", async ({operation, index, runs, formats}) => {
  const doc = fixture(); doc.sheets[sheetId].rowFormats = [{start: 4, end: 4, format: {}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation, index, count: 1})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(sheet.rowFormats).toEqual(runs); expect(Object.hasOwn(sheet, "rowFormats")).toBe(runs !== undefined);
    expect([4, 5].map(row => runtime.snapshot().authoredFormat(sheetId, {row, col: 2}))).toEqual(formats);
    expect(sheet.cells).toEqual([]); strictReload(runtime, {});
  } finally {runtime.dispose();}
});
it("prints C3:C7 with an explicit-default row masking yellow columns", () => {
  const doc = fixture(); doc.sheets[sheetId].rowFormats = [{start: 4, end: 4, format: {}}];
  const runtime = load(doc);
  try {
    expect(runtime.snapshot().axisFormatRuns(sheetId, [area(2, 2, 6, 2)], 10)).toEqual({runs: [
      {row: 2, startCol: 2, endCol: 2, format: {bgColor: {hex: "#ffff00"}, bold: true, textColor: {hex: "#000000"}}},
      {row: 3, startCol: 2, endCol: 2, format: {bgColor: {hex: "#ffff00"}, bold: true, textColor: {hex: "#000000"}}},
      {row: 4, startCol: 2, endCol: 2, format: {textColor: {hex: "#000000"}}},
      {row: 5, startCol: 2, endCol: 2, format: {bgColor: {hex: "#ffff00"}, bold: true, textColor: {hex: "#000000"}}},
      {row: 6, startCol: 2, endCol: 2, format: {bgColor: {hex: "#ffff00"}, bold: true, textColor: {hex: "#000000"}}},
    ], exceeded: false});
  } finally {runtime.dispose();}
});
it.each(["cells.clearFormatting", "cells.clearAll"] as const)("rejects %s on a generated whole axis without publishing", async kind => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}]});
    expect((await runtime.execute({kind: "pivot.create", name: "Summary", sheetId, anchor: {row: 0, col: 4},
      source: {kind: "range", sheetId, range: area(0, 0, 1, 0), fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute({kind, sheetId, ranges: [column(4)]})).toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(runtime.snapshot()).toBe(before);
    expect(await runtime.execute({kind, sheetId, ranges: [row(0)]})).toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("rejects whole rows beyond the grid without formatCells permission", async () => {
  const doc = fixture(); doc.sheets[sheetId].protection = {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS};
  const runtime = load(doc), before = runtime.snapshot();
  try {
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(500)]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("subtracts merged whole-axis intervals and uses remaining columns for row defaults", async () => {
  const doc = fixture(), sheet = doc.sheets[sheetId];
  sheet.columnFormats = [{start: 1, end: 5, format: {bgColor: "#FFFF00"}}];
  sheet.rowFormats = [{start: 1, end: 8, format: {bold: true}}, {start: 500, end: 500, format: {}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(2), column(3), row(3), row(4)]})).status).toBe("committed");
    const post = runtime.snapshot().document().sheets[sheetId];
    expect(post.columnFormats).toEqual([{start: 1, end: 1, format: {bgColor: "#ffff00"}}, {start: 4, end: 5, format: {bgColor: "#ffff00"}}]);
    expect(post.rowFormats).toEqual([{start: 1, end: 2, format: {bold: true}}, {start: 3, end: 4, format: {}},
      {start: 5, end: 8, format: {bold: true}}, {start: 500, end: 500, format: {}}]);
    expect(post.cells).toHaveLength(12);
    expect(post.cells.map(cell => [cell.row, cell.col, cell.data.format])).toEqual([
      [1, 2, {}], [1, 3, {}], [2, 2, {}], [2, 3, {}], [5, 2, {}], [5, 3, {}],
      [6, 2, {}], [6, 3, {}], [7, 2, {}], [7, 3, {}], [8, 2, {}], [8, 3, {}],
    ]);
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(1), column(4), column(5), row(3, 4)]})).status).toBe("committed");
    const final = runtime.snapshot().document().sheets[sheetId];
    expect(Object.hasOwn(final, "columnFormats")).toBe(false);
    expect(final.rowFormats).toEqual([{start: 1, end: 2, format: {bold: true}}, {start: 5, end: 8, format: {bold: true}}, {start: 500, end: 500, format: {}}]);
    strictReload(runtime, {});
  } finally {runtime.dispose();}
});

it("omits rowFormats after clearing the only row run with no column runs", async () => {
  const doc = fixture(); delete doc.sheets[sheetId].columnFormats;
  doc.sheets[sheetId].rowFormats = [{start: 4, end: 4, format: {bgColor: "#0000FF"}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(4)]})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(Object.hasOwn(sheet, "rowFormats")).toBe(false); expect(sheet.cells).toEqual([]);
  } finally {runtime.dispose();}
});

it("protects column protection beyond the grid from a new default row mask", async () => {
  const doc = fixture(), sheet = doc.sheets[sheetId];
  sheet.columnFormats = [{start: 30, end: 30, format: {locked: false}}];
  sheet.protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}};
  const runtime = load(doc), before = runtime.snapshot();
  try {
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(500)]}))
      .toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
  } finally {runtime.dispose();}
});
it.each(["row", "whole-sheet"] as const)("protects hiddenFormula-only rows beyond the grid on %s clear", async axis => {
  const doc = fixture(), sheet = doc.sheets[sheetId];
  delete sheet.columnFormats;
  sheet.rowFormats = [{start: 500, end: 500, format: {hiddenFormula: false}}];
  sheet.protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}};
  const runtime = load(doc), before = runtime.snapshot();
  try {
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [axis === "row" ? row(500) : wholeSheet]}))
      .toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
  } finally {runtime.dispose();}
});
it.each([true, false])("clears one interval spanning several row runs with columns=%s", async columns => {
  const doc = fixture(), sheet = doc.sheets[sheetId];
  if (!columns) delete sheet.columnFormats;
  sheet.rowFormats = [{start: 2, end: 2, format: {bold: true}}, {start: 4, end: 4, format: {italic: true}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [row(1, 5)]})).status).toBe("committed");
    const post = runtime.snapshot().document().sheets[sheetId];
    expect(post.rowFormats).toEqual(columns ? [{start: 1, end: 5, format: {}}] : undefined);
    expect(Object.hasOwn(post, "rowFormats")).toBe(columns);
    expect(post.cells).toEqual([]);
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 4, col: 2})).toEqual(columns ? {} : undefined);
  } finally {runtime.dispose();}
});
it("rejects pivot intersections geometrically before whole-sheet and outside-grid materialization", async () => {
  const doc = fixture();
  doc.sheets[sheetId].rowFormats = [{start: 0, end: 4999, format: {bold: true}}];
  const runtime = load(doc, {maxMaterializedCells: 2000});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", name: "Summary", sheetId, anchor: {row: 0, col: 4},
      source: {kind: "range", sheetId, range: area(0, 0, 1, 0), fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [wholeSheet]}))
      .toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(runtime.snapshot()).toBe(before);
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [column(4)]}))
      .toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(runtime.snapshot()).toBe(before);
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [area(0, 4)]}))
      .toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
  } finally {runtime.dispose();}
});
