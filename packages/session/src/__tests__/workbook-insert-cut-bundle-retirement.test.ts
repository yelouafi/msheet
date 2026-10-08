import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import type {CellCommentThread, CellRange} from "@msheet/core/types";
import {getCellBorderStyle} from "@msheet/core/borders";
import {createWorkbookSession, loadWorkbookSession} from "../runtime";
import {createPivotRangeSource} from "@msheet/pivot";
const INSERT_CUT_SOURCE_RANGE: CellRange = {
  start: { row: 1, col: 0 },
  end: { row: 2, col: 1 },
};

const INSERT_CUT_TARGET_RANGE: CellRange = {
  start: { row: 4, col: 4 },
  end: { row: 5, col: 5 },
};

const SOURCE_BORDER_STYLE = {
  color: "#2563eb",
  lineStyle: "dashed" as const,
  width: 2,
};

const LANE_BORDER_STYLE = {
  color: "#16a34a",
  lineStyle: "double" as const,
  width: 3,
};

const SOURCE_COMMENT_THREAD: CellCommentThread = {
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
    userId: "ada@example.test",
  }],
  comments: [{
    id: "22222222-2222-4222-8222-222222222222",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T10:00:00.000Z",
    text: "Move this rich cell",
    mentions: [{
      id: "33333333-3333-4333-8333-333333333333",
      personId: "11111111-1111-4111-8111-111111111111",
      startIndex: 0,
      length: 4,
    }],
  }],
};

const cases = ([false, true] as const).flatMap(cross => (["down", "right"] as const).map(shift => ({cross, shift})));
const create = () => createWorkbookSession({rows: 14, cols: 14}, error => {throw error;});
type Session = ReturnType<typeof create>;
const shifted = (shift: "down" | "right", times = 1) => ({
  start: {row: 4 + (shift === "down" ? 2 * times : 0), col: 4 + (shift === "right" ? 2 * times : 0)},
  end: {row: 5 + (shift === "down" ? 2 * times : 0), col: 5 + (shift === "right" ? 2 * times : 0)},
});
async function fixture(cross: boolean, shift: "down" | "right") {
  let s = create(); const source = "sheet-1";
  try {
    await s.execute({kind: "sheet.rename", sheetId: source, name: "Inputs"});
    if (cross) await s.createSheet("Report"); const target = s.snapshot().activeSheetId;
    await s.createSheet("Audit"); const audit = s.snapshot().activeSheetId;
    const targetName = cross ? "Report" : "Inputs", auditFormula = `=Inputs!A2&${targetName}!E5`;
    const sourceFormula = cross ? '=A2&"-"&Report!E5' : '=A2&"-"&E5';
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: source, writes: [{row: 1, col: 0, input: "Source"}, {row: 1, col: 1, input: sourceFormula}, {row: 2, col: 0, input: "10"}, {row: 2, col: 1, input: "20"}]},
      {kind: "cells.format", sheetId: source, writes: [{row: 1, col: 0, format: {align: "center", bgColor: "#dbeafe", bold: true, textColor: "#1e3a8a"}}, {row: 1, col: 1, format: {displayFormat: "0.00", italic: true}}, {row: 2, col: 0, format: {underline: true}}, {row: 2, col: 1, format: {wrapStyle: "wrap"}}]},
      {kind: "cells.annotate", sheetId: source, writes: [{row: 1, col: 0, hyperlink: {kind: "external", target: "https://example.test/source", tooltip: "source link"}, note: {author: "Ada", text: "Source note"}, commentThread: SOURCE_COMMENT_THREAD}]},
      {kind: "cells.borders", sheetId: source, writes: [{row: 1, col: 0, side: "top", style: SOURCE_BORDER_STYLE}]},
      {kind: "conditionalFormat.create", sheetId: source, position: "first", definition: {ranges: [INSERT_CUT_SOURCE_RANGE], condition: {type: "text", operator: "contains", value: "Source"}, format: {bgColor: "#eff6ff", bold: true}}},
      {kind: "dataValidation.create", sheetId: source, definition: {ranges: [INSERT_CUT_SOURCE_RANGE], condition: {kind: "list", source: {kind: "literal", values: ["Source", "10", "20"]}}, allowBlank: true, invalidBehavior: "warn"}},
      {kind: "cells.write", sheetId: target, writes: [{row: 4, col: 4, input: "Lane"}, {row: 4, col: 5, input: "Lane peer"}, {...shifted(shift).start, input: "Lane tail"}]},
      {kind: "cells.format", sheetId: target, writes: [{row: 4, col: 4, format: {bgColor: "#dcfce7", italic: true, textColor: "#14532d"}}]},
      {kind: "cells.annotate", sheetId: target, writes: [{row: 4, col: 4, hyperlink: {kind: "external", target: "https://example.test/lane"}, note: {author: "Grace", text: "Shifted lane note"}}]},
      {kind: "cells.borders", sheetId: target, writes: [{row: 4, col: 4, side: "top", style: LANE_BORDER_STYLE}]},
      {kind: "conditionalFormat.create", sheetId: target, position: "first", definition: {ranges: [INSERT_CUT_TARGET_RANGE], condition: {type: "text", operator: "contains", value: "Lane"}, format: {textColor: "#166534"}}},
      {kind: "dataValidation.create", sheetId: target, definition: {ranges: [INSERT_CUT_TARGET_RANGE], condition: {kind: "list", source: {kind: "literal", values: ["Lane", "Lane peer"]}}, allowBlank: true, invalidBehavior: "warn"}},
    ]})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "name.setRange", sheetId: source, name: "MovedSource", ...INSERT_CUT_SOURCE_RANGE},
      {kind: "name.setRange", sheetId: target, name: "ShiftedLane", ...INSERT_CUT_TARGET_RANGE},
      {kind: "name.setFormula", sheetId: audit, name: "ComposedOwner", refersTo: auditFormula, baseCell: {row: 0, col: 0}},
      {kind: "cells.write", sheetId: audit, writes: [{row: 0, col: 0, input: auditFormula}, {row: 0, col: 7, input: "Label"}, {row: 0, col: 8, input: "Derived"}, {row: 1, col: 7, input: "row"}, {row: 7, col: 0, input: "Jump to source"}]},
      {kind: "cells.annotate", sheetId: audit, writes: [{row: 7, col: 0, hyperlink: {kind: "range", sheetId: source, range: INSERT_CUT_SOURCE_RANGE}}]},
      {kind: "conditionalFormat.create", sheetId: audit, definition: {ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}], condition: {type: "formula", formula: `${auditFormula}<>""`}, format: {bold: true}}},
      {kind: "dataValidation.create", sheetId: audit, definition: {ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}], condition: {kind: "customFormula", formula: `${auditFormula}<>""`, formulaAnchor: {row: 5, col: 0}}, invalidBehavior: "warn", allowBlank: true}},
      {kind: "table.create", sheetId: audit, name: "InsertCutOwners", start: {row: 0, col: 7}, end: {row: 2, col: 8}, hasHeaders: true},
      {kind: "chart.create", definition: {sheetId: audit, name: "Chart", zIndex: 0, anchor: {cell: {row: 7, col: 7}, offsetX: 12, offsetY: 12, width: 420, height: 260}, chart: {type: "column", source: {kind: "range", orientation: "columns", sheetId: source, range: INSERT_CUT_SOURCE_RANGE}, categorySource: {sheetId: target, range: {start: INSERT_CUT_TARGET_RANGE.start, end: {row: 5, col: 4}}}}}},
    ]})).toMatchObject({status: "committed"});
    const table = Object.values(s.snapshot().workbook.tables)[0];
    expect(await s.execute({kind: "table.setColumnFormula", tableId: table.id, columnId: table.columns[1].id, formula: auditFormula, overridePolicy: "replace"})).toMatchObject({status: "committed"});
    const pivotSourceId = `insert-cut-${cross ? "cross-sheet" : "same-sheet"}-${shift}`;
    const document = JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
    document.pivotSources[pivotSourceId] = createPivotRangeSource({id: pivotSourceId, sheetId: source, range: INSERT_CUT_SOURCE_RANGE});
    const loaded = loadWorkbookSession(document, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    s.dispose(); s = loaded.session;
    await s.clearHistory();
    return {s, source, target, shift, audit, targetName, tableId: table.id, pivotSourceId};
  } catch (error) {s.dispose(); throw error;}
}
type Fixture = Awaited<ReturnType<typeof fixture>>;
function prepare(f: Fixture) {
  f.s.select(f.source, {activeCell: INSERT_CUT_SOURCE_RANGE.start, ranges: [INSERT_CUT_SOURCE_RANGE]});
  expect(f.s.cutSelection()).toMatchObject({status: "cut"});
  f.s.selectCell(f.target, INSERT_CUT_TARGET_RANGE.start);
}
function verifyBundles(f: Fixture, before: ReturnType<Session["snapshot"]>) {
  const w = f.s.snapshot().workbook, lane = shifted(f.shift);
  expect(w.cell(f.target, {row: 4, col: 4})).toMatchObject({input: "Source", format: {align: "center", bgColor: "#dbeafe", bold: true, textColor: "#1e3a8a"}, hyperlink: {kind: "external", target: "https://example.test/source", tooltip: "source link"}, note: {author: "Ada", text: "Source note"}});
  expect(w.cell(f.target, {row: 4, col: 4})?.commentThread).toEqual(SOURCE_COMMENT_THREAD);
  expect(w.cell(f.target, {row: 4, col: 5})).toMatchObject({input: `=E5&"-"&${f.targetName === "Report" ? "Report!" : ""}${f.shift === "down" ? "E7" : "G5"}`, format: {displayFormat: "0.00", italic: true}});
  expect(w.cell(f.target, {row: 5, col: 4})).toMatchObject({input: "10", format: {underline: true}});
  expect(w.cell(f.target, {row: 5, col: 5})).toMatchObject({input: "20", format: {wrapStyle: "wrap"}});
  expect(getCellBorderStyle(w.sheet(f.target).borderEdges, 4, 4, "top")).toMatchObject(SOURCE_BORDER_STYLE);
  expect(w.sheet(f.target).conditionalFormats).toContainEqual(expect.objectContaining({ranges: [INSERT_CUT_TARGET_RANGE], condition: {type: "text", operator: "contains", value: "Source"}}));
  expect(w.dataValidation(f.target, {row: 4, col: 4})?.rule).toMatchObject({ranges: [INSERT_CUT_TARGET_RANGE], condition: {kind: "list", source: {kind: "literal", values: ["Source", "10", "20"]}}});
  expect(w.cell(f.target, lane.start)).toMatchObject({input: "Lane", format: {bgColor: "#dcfce7", italic: true, textColor: "#14532d"}, hyperlink: {kind: "external", target: "https://example.test/lane"}, note: {author: "Grace", text: "Shifted lane note"}});
  expect(w.cell(f.target, shifted(f.shift, 2).start)?.input).toBe("Lane tail");
  expect(getCellBorderStyle(w.sheet(f.target).borderEdges, lane.start.row, lane.start.col, "top")).toMatchObject(LANE_BORDER_STYLE);
  const cfId = before.workbook.sheet(f.target).conditionalFormats!.find(rule => rule.condition.type === "text" && rule.condition.value === "Lane")!.id;
  const dvId = before.workbook.dataValidation(f.target, {row: 4, col: 4})!.rule.id;
  expect(w.sheet(f.target).conditionalFormats!.find(rule => rule.id === cfId)?.ranges).toEqual([lane]);
  expect(w.sheet(f.target).dataValidationRules!.find(rule => rule.id === dvId)?.ranges).toEqual([lane]);
}
it.each(cases)("publishes once per original cut/undo/redo (cross-sheet $cross, $shift)", async ({cross, shift}) => {
  const f = await fixture(cross, shift), s = f.s;
  try {
    prepare(f); const before = s.snapshot(), revisions: number[] = []; let revision = before.workbook.revision;
    const stop = s.subscribe(snapshot => {if (snapshot.workbook.revision !== revision) {revision = snapshot.workbook.revision; revisions.push(revision);}});
    try {
      expect(before.history).toMatchObject({undoDepth: 0, redoDepth: 0});
      expect(await s.execute({kind: "session.insertCutCells", shift})).toMatchObject({status: "committed"});
      const after = s.snapshot(); expect(after.clipboard).toBeNull(); expect(after.clipboardOverlayVisible).toBe(false); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(after.selection).toMatchObject({activeCell: INSERT_CUT_TARGET_RANGE.start, ranges: [INSERT_CUT_TARGET_RANGE]});
      expect(revisions).toEqual([before.workbook.revision + 1]);
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(s.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 1});
      expect(s.snapshot().clipboard).toBeNull(); expect(s.snapshot().clipboardOverlayVisible).toBe(false);
      expect(revisions).toEqual([before.workbook.revision + 1, before.workbook.revision + 2]);
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(s.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(s.snapshot().clipboard).toBeNull(); expect(s.snapshot().clipboardOverlayVisible).toBe(false);
      expect(revisions).toEqual([before.workbook.revision + 1, before.workbook.revision + 2, before.workbook.revision + 3]);
    } finally {stop();}
  } finally {s.dispose();}
});
it.each(cases)("moves all original rich stores and clears the source (cross-sheet $cross, $shift)", async ({cross, shift}) => {
  const f = await fixture(cross, shift), s = f.s;
  try {
    prepare(f); const before = s.snapshot();
    expect(await s.execute({kind: "session.insertCutCells", shift})).toMatchObject({status: "committed"});
    verifyBundles(f, before);
    const w = s.snapshot().workbook;
    for (let row = 1; row <= 2; row++) for (let col = 0; col <= 1; col++) expect(w.cell(f.source, {row, col})).toBeUndefined();
    expect(getCellBorderStyle(w.sheet(f.source).borderEdges, 1, 0, "top")).toBeUndefined();
    expect(w.dataValidation(f.source, {row: 1, col: 0})).toBeNull();
    expect(w.sheet(f.source).conditionalFormats?.some(rule => rule.ranges.some(range => range.start.row <= 1 && range.end.row >= 1 && range.start.col <= 0 && range.end.col >= 0)) ?? false).toBe(false);
  } finally {s.dispose();}
});
it.each(cases)("composes original shift and cut for every reference owner (cross-sheet $cross, $shift)", async ({cross, shift}) => {
  const f = await fixture(cross, shift), s = f.s;
  try {
    prepare(f);
    expect(await s.execute({kind: "session.insertCutCells", shift})).toMatchObject({status: "committed"});
    const w = s.snapshot().workbook, lane = shifted(shift), formula = `=${f.targetName}!E5&${f.targetName}!${shift === "down" ? "E7" : "G5"}`;
    expect(w.cell(f.audit, {row: 0, col: 0})?.input).toBe(formula);
    expect(Object.values(w.namedRanges).find(name => name.name === "ComposedOwner")?.refersTo).toBe(formula);
    expect(w.tables[f.tableId].columns[1].calculatedFormula).toBe(formula);
    expect(w.sheet(f.audit).conditionalFormats![0].condition).toEqual({type: "formula", formula: `${formula}<>""`});
    expect(w.dataValidation(f.audit, {row: 5, col: 0})?.rule.condition).toMatchObject({kind: "customFormula", formula: `${formula}<>""`});
    expect(Object.values(w.namedRanges).find(name => name.name === "MovedSource")).toMatchObject({sheetId: f.target, ...INSERT_CUT_TARGET_RANGE});
    expect(Object.values(w.namedRanges).find(name => name.name === "ShiftedLane")).toMatchObject({sheetId: f.target, ...lane});
    expect(w.document().pivotSources[f.pivotSourceId]).toMatchObject({kind: "range", sheetId: f.target, range: INSERT_CUT_TARGET_RANGE});
    const chart = w.object("object-1")!.chart;
    expect(chart?.source).toEqual({kind: "range", orientation: "columns", sheetId: f.target, range: INSERT_CUT_TARGET_RANGE});
    expect(chart?.categorySource).toEqual({sheetId: f.target, range: {start: lane.start, end: {row: lane.end.row, col: lane.start.col}}});
    expect(w.cell(f.audit, {row: 7, col: 0})?.hyperlink).toEqual({kind: "range", sheetId: f.target, range: INSERT_CUT_TARGET_RANGE});
  } finally {s.dispose();}
});
