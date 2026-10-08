import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import type {CellCommentThread, CellRange} from "@msheet/core/types";
import {getCellBorderStyle} from "@msheet/core/borders";
import {createWorkbookSession} from "../runtime";
import {expectCopiedCommentThread} from "./helpers/copied-comment-thread";
const INSERT_COPY_SOURCE_RANGE: CellRange = {
  start: { row: 1, col: 0 },
  end: { row: 2, col: 1 },
};

const INSERT_COPY_TARGET_RANGE: CellRange = {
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

const COPY_COMMENT_THREAD: CellCommentThread = {
  persons: [{
    id: "41111111-1111-4111-8111-111111111111",
    displayName: "Copy Author",
    userId: "copy-author@example.test",
  }],
  comments: [{
    id: "42222222-2222-4222-8222-222222222222",
    personId: "41111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T11:00:00.000Z",
    text: "Copy this rich cell",
    mentions: [{
      id: "43333333-3333-4333-8333-333333333333",
      personId: "41111111-1111-4111-8111-111111111111",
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
  const s = create(), source = "sheet-1";
  try {
    await s.execute({kind: "sheet.rename", sheetId: source, name: "CopySource"});
    if (cross) await s.createSheet("CopyTarget"); const target = s.snapshot().activeSheetId;
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: source, writes: [{row: 1, col: 0, input: "Source"}, {row: 1, col: 1, input: '=A2&"-copy"'}, {row: 2, col: 0, input: "10"}, {row: 2, col: 1, input: "20"}]},
      {kind: "cells.format", sheetId: source, writes: [{row: 1, col: 0, format: {align: "center", bgColor: "#dbeafe", bold: true, textColor: "#1e3a8a"}}, {row: 1, col: 1, format: {displayFormat: "0.00", italic: true}}, {row: 2, col: 0, format: {underline: true}}, {row: 2, col: 1, format: {wrapStyle: "wrap"}}]},
      {kind: "cells.annotate", sheetId: source, writes: [{row: 1, col: 0, hyperlink: {kind: "range", sheetId: source, range: INSERT_COPY_SOURCE_RANGE, tooltip: "source range link"}, note: {author: "Ada", text: "Source copy note"}, commentThread: COPY_COMMENT_THREAD}]},
      {kind: "cells.borders", sheetId: source, writes: [{row: 1, col: 0, side: "top", style: SOURCE_BORDER_STYLE}]},
      {kind: "conditionalFormat.create", sheetId: source, position: "first", definition: {ranges: [INSERT_COPY_SOURCE_RANGE], condition: {type: "text", operator: "contains", value: "Source"}, format: {bgColor: "#eff6ff", bold: true}}},
      {kind: "dataValidation.create", sheetId: source, definition: {ranges: [INSERT_COPY_SOURCE_RANGE], condition: {kind: "list", source: {kind: "literal", values: ["Source", "10", "20"]}}, allowBlank: true, invalidBehavior: "warn"}},
      {kind: "cells.write", sheetId: target, writes: [{row: 4, col: 4, input: "Lane"}, {row: 4, col: 5, input: "Lane peer"}, {...shifted(shift).start, input: "Lane tail"}]},
      {kind: "cells.format", sheetId: target, writes: [{row: 4, col: 4, format: {bgColor: "#dcfce7", italic: true, textColor: "#14532d"}}]},
      {kind: "cells.annotate", sheetId: target, writes: [{row: 4, col: 4, hyperlink: {kind: "external", target: "https://example.test/copy-lane"}, note: {author: "Grace", text: "Shifted copy lane note"}}]},
      {kind: "cells.borders", sheetId: target, writes: [{row: 4, col: 4, side: "top", style: LANE_BORDER_STYLE}]},
      {kind: "conditionalFormat.create", sheetId: target, position: "first", definition: {ranges: [INSERT_COPY_TARGET_RANGE], condition: {type: "text", operator: "contains", value: "Lane"}, format: {textColor: "#166534"}}},
      {kind: "dataValidation.create", sheetId: target, definition: {ranges: [INSERT_COPY_TARGET_RANGE], condition: {kind: "list", source: {kind: "literal", values: ["Lane", "Lane peer"]}}, allowBlank: true, invalidBehavior: "warn"}},
    ]})).toMatchObject({status: "committed"});
    await s.clearHistory();
    return {s, source, target, shift};
  } catch (error) {s.dispose(); throw error;}
}
type Fixture = Awaited<ReturnType<typeof fixture>>;
function prepare(f: Fixture, cut = false) {
  f.s.select(f.source, {activeCell: INSERT_COPY_SOURCE_RANGE.start, ranges: [INSERT_COPY_SOURCE_RANGE]});
  expect(cut ? f.s.cutSelection() : f.s.copySelection()).toMatchObject({status: cut ? "cut" : "copied"});
  f.s.selectCell(f.target, INSERT_COPY_TARGET_RANGE.start);
}
function sourceSnapshot(s: Session, id: string) {
  const w = s.snapshot().workbook;
  const cf = w.sheet(id).conditionalFormats!.find(rule => rule.condition.type === "text" && rule.condition.value === "Source")!;
  const {priority: _priority, ...rule} = cf;
  return {cells: [...w.cells(id, INSERT_COPY_SOURCE_RANGE)], border: getCellBorderStyle(w.sheet(id).borderEdges, 1, 0, "top"), cf: rule, dv: w.dataValidation(id, {row: 1, col: 0})?.rule};
}
function verifyBundles(f: Fixture, before: ReturnType<Session["snapshot"]>) {
  const w = f.s.snapshot().workbook, lane = shifted(f.shift);
  expect(w.cell(f.target, {row: 4, col: 4})).toMatchObject({input: "Source", format: {align: "center", bgColor: "#dbeafe", bold: true, textColor: "#1e3a8a"}, hyperlink: {kind: "range", sheetId: f.source, range: INSERT_COPY_SOURCE_RANGE, tooltip: "source range link"}, note: {author: "Ada", text: "Source copy note"}});
  expectCopiedCommentThread(w.cell(f.target, {row: 4, col: 4})?.commentThread, COPY_COMMENT_THREAD);
  expect(w.cell(f.target, {row: 4, col: 5})).toMatchObject({input: '=E5&"-copy"', format: {displayFormat: "0.00", italic: true}});
  expect(w.cell(f.target, {row: 5, col: 4})).toMatchObject({input: "10", format: {underline: true}});
  expect(w.cell(f.target, {row: 5, col: 5})).toMatchObject({input: "20", format: {wrapStyle: "wrap"}});
  expect(getCellBorderStyle(w.sheet(f.target).borderEdges, 4, 4, "top")).toMatchObject(SOURCE_BORDER_STYLE);
  expect(w.sheet(f.target).conditionalFormats).toContainEqual(expect.objectContaining({ranges: [INSERT_COPY_TARGET_RANGE], condition: {type: "text", operator: "contains", value: "Source"}}));
  expect(w.dataValidation(f.target, {row: 4, col: 4})?.rule).toMatchObject({ranges: [INSERT_COPY_TARGET_RANGE], condition: {kind: "list", source: {kind: "literal", values: ["Source", "10", "20"]}}});
  expect(w.cell(f.target, lane.start)).toMatchObject({input: "Lane", format: {bgColor: "#dcfce7", italic: true, textColor: "#14532d"}, hyperlink: {kind: "external", target: "https://example.test/copy-lane"}, note: {author: "Grace", text: "Shifted copy lane note"}});
  expect(w.cell(f.target, shifted(f.shift, 2).start)?.input).toBe("Lane tail");
  expect(getCellBorderStyle(w.sheet(f.target).borderEdges, lane.start.row, lane.start.col, "top")).toMatchObject(LANE_BORDER_STYLE);
  const cfId = before.workbook.sheet(f.target).conditionalFormats!.find(rule => rule.condition.type === "text" && rule.condition.value === "Lane")!.id;
  const dvId = before.workbook.dataValidation(f.target, {row: 4, col: 4})!.rule.id;
  expect(w.sheet(f.target).conditionalFormats!.find(rule => rule.id === cfId)?.ranges).toEqual([lane]);
  expect(w.sheet(f.target).dataValidationRules!.find(rule => rule.id === dvId)?.ranges).toEqual([lane]);
}
it.each(cases)("preserves all original rich stores and displaced lane (cross-sheet $cross, $shift)", async ({cross, shift}) => {
  const f = await fixture(cross, shift);
  try {
    prepare(f); const before = f.s.snapshot(), source = sourceSnapshot(f.s, f.source), exported = f.s.exportClipboardDocuments();
    expect(await f.s.execute({kind: "session.insertCopiedCells", shift})).toMatchObject({status: "committed"});
    verifyBundles(f, before); expect(sourceSnapshot(f.s, f.source)).toEqual(source);
    expect(f.s.snapshot().clipboard).toBe(before.clipboard); expect(f.s.snapshot().clipboardOverlayVisible).toBe(false);
    expect(f.s.exportClipboardDocuments()).toEqual(exported);
  } finally {f.s.dispose();}
});
it.each(cases)("publishes once per original copy/undo/redo (cross-sheet $cross, $shift)", async ({cross, shift}) => {
  const f = await fixture(cross, shift), s = f.s;
  try {
    prepare(f); const before = s.snapshot(), revisions: number[] = []; let revision = before.workbook.revision;
    const stop = s.subscribe(snapshot => {if (snapshot.workbook.revision !== revision) {revision = snapshot.workbook.revision; revisions.push(revision);}});
    try {
      expect(before.history).toMatchObject({undoDepth: 0, redoDepth: 0});
      expect(await s.execute({kind: "session.insertCopiedCells", shift})).toMatchObject({status: "committed"});
      const after = s.snapshot(); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(after.selection).toMatchObject({activeCell: INSERT_COPY_TARGET_RANGE.start, ranges: [INSERT_COPY_TARGET_RANGE]});
      expect(revisions).toEqual([before.workbook.revision + 1]);
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(s.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 1});
      expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(false);
      expect(revisions).toEqual([before.workbook.revision + 1, before.workbook.revision + 2]);
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(s.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(false);
      expect(revisions).toEqual([before.workbook.revision + 1, before.workbook.revision + 2, before.workbook.revision + 3]);
    } finally {stop();}
  } finally {s.dispose();}
});
it("reuses the original rich copy for a second insertion at I10", async () => {
  const f = await fixture(true, "down"), s = f.s;
  try {
    prepare(f); const capture = s.snapshot().clipboard, exported = s.exportClipboardDocuments();
    expect(await s.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "committed"});
    s.goTo("I10"); expect(await s.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(f.target, {row: 9, col: 8})).toMatchObject({input: "Source", note: {author: "Ada", text: "Source copy note"}});
    expect(s.snapshot().workbook.cell(f.target, {row: 9, col: 9})?.input).toBe('=I10&"-copy"');
    expect(s.snapshot().clipboard).toBe(capture); expect(s.snapshot().clipboardOverlayVisible).toBe(false);
    expect(s.exportClipboardDocuments()).toEqual(exported); expect(s.snapshot().history.undoDepth).toBe(2);
  } finally {s.dispose();}
});
it("keeps original cut insertion separate from reusable copy", async () => {
  const f = await fixture(true, "down"), s = f.s;
  try {
    prepare(f, true);
    expect(await s.execute({kind: "session.insertCutCells", shift: "down"})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(f.target, {row: 4, col: 4})).toMatchObject({input: "Source", hyperlink: {kind: "range", sheetId: f.target, range: INSERT_COPY_TARGET_RANGE}, note: {author: "Ada", text: "Source copy note"}});
    for (let row = 1; row <= 2; row++) for (let col = 0; col <= 1; col++) expect(s.snapshot().workbook.cell(f.source, {row, col})).toBeUndefined();
    expect(s.snapshot().clipboard).toBeNull(); expect(s.snapshot().clipboardOverlayVisible).toBe(false);
  } finally {s.dispose();}
});
