import {presentCellFormat} from "@msheet/core/cell-format";
import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import type {CellCommentThread, CellCoord} from "@msheet/core/types";
import {getCellBorderStyle} from "@msheet/core/borders";
import {createWorkbookSession} from "../runtime";
import {expectCopiedCommentThread} from "./helpers/copied-comment-thread";
const THREAD: CellCommentThread = {persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Ada"}], comments: [{id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2026-08-21T10:00:00.000Z", text: "Rich cell comment"}]};
const create = () => createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
type Session = ReturnType<typeof create>;
type Spec = {label: string; formatColor: string; borderColor: string};
async function add(s: Session, sheetId: string, coord: CellCoord, spec: Spec) {
  expect(await s.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{...coord, input: spec.label}]},
    {kind: "cells.format", sheetId, writes: [{...coord, format: {bgColor: spec.formatColor, bold: true}}]},
    {kind: "cells.annotate", sheetId, writes: [{...coord, hyperlink: {kind: "external", target: `https://example.test/${spec.label}`}, note: {author: "Ada", text: `${spec.label} note`}, commentThread: THREAD}]},
    {kind: "cells.borders", sheetId, writes: [{...coord, side: "top", style: {color: spec.borderColor, lineStyle: "dashed", width: 2}}]},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: coord, end: coord}], condition: {kind: "list", source: {kind: "literal", values: [spec.label]}}, invalidBehavior: "warn", allowBlank: true}},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: coord, end: coord}], condition: {type: "text", operator: "contains", value: spec.label}, format: {textColor: spec.borderColor}}},
  ]})).toMatchObject({status: "committed"});
}
function rich(s: Session, sheetId: string, coord: CellCoord, spec: Spec, copied = false) {
  const workbook = s.snapshot().workbook, cell = workbook.cell(sheetId, coord);
  expect(cell).toMatchObject({input: spec.label, format: {bgColor: spec.formatColor, bold: true}, hyperlink: {target: `https://example.test/${spec.label}`}, note: {author: "Ada", text: `${spec.label} note`}});
  if (copied) expectCopiedCommentThread(cell?.commentThread, THREAD); else expect(cell?.commentThread).toEqual(THREAD);
  expect(workbook.dataValidation(sheetId, coord)?.rule.condition).toEqual({kind: "list", source: {kind: "literal", values: [spec.label]}});
  expect(workbook.sheet(sheetId).conditionalFormats?.find(rule => rule.ranges.some(r => coord.row >= r.start.row && coord.row <= r.end.row && coord.col >= r.start.col && coord.col <= r.end.col))?.condition).toEqual({type: "text", operator: "contains", value: spec.label});
  expect(presentCellFormat(workbook.format(sheetId, coord).format)?.textColor).toBe(spec.borderColor);
  expect(getCellBorderStyle(workbook.sheet(sheetId).borderEdges, coord.row, coord.col, "top")).toMatchObject({color: spec.borderColor, lineStyle: "dashed", width: 2});
}
it("copies original rich source down while shifting both source and destination bundles", async () => {
  const s = create(), sheetId = "sheet-1";
  try {
    const source = {row: 6, col: 1}, target = {row: 1, col: 1};
    const sourceSpec = {label: "source", formatColor: "#dbeafe", borderColor: "#2563eb"};
    const targetSpec = {label: "target", formatColor: "#dcfce7", borderColor: "#16a34a"};
    await add(s, sheetId, source, sourceSpec); await add(s, sheetId, target, targetSpec);
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "=B2"}]}); await s.clearHistory();
    s.selectCell(sheetId, source); s.copySelection(); s.selectCell(sheetId, target); const before = s.snapshot().workbook.document();
    expect(await s.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "committed"});
    rich(s, sheetId, target, sourceSpec, true); rich(s, sheetId, {row: 2, col: 1}, targetSpec); rich(s, sheetId, {row: 7, col: 1}, sourceSpec);
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 4})?.input).toBe("=B3");
    expect(s.snapshot().history.undoDepth).toBe(1); const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
it("cuts original rich cross-sheet source and shifts the destination bundle right", async () => {
  const s = create(), sourceSheetId = "sheet-1", targetSheetId = "sheet-2";
  try {
    await s.execute({kind: "sheet.create", name: "Sheet2"});
    const source = {row: 2, col: 2}, target = {row: 1, col: 1};
    const sourceSpec = {label: "cut-source", formatColor: "#fef3c7", borderColor: "#d97706"};
    const targetSpec = {label: "right-target", formatColor: "#fce7f3", borderColor: "#db2777"};
    await add(s, sourceSheetId, source, sourceSpec); await add(s, targetSheetId, target, targetSpec);
    await s.execute({kind: "cells.write", sheetId: targetSheetId, writes: [{row: 0, col: 4, input: "=B2"}]}); await s.clearHistory();
    s.selectCell(sourceSheetId, source); s.cutSelection(); s.selectCell(targetSheetId, target); const before = s.snapshot().workbook.document();
    expect(await s.execute({kind: "session.insertCutCells", shift: "right"})).toMatchObject({status: "committed"});
    rich(s, targetSheetId, target, sourceSpec); rich(s, targetSheetId, {row: 1, col: 2}, targetSpec);
    const workbook = s.snapshot().workbook;
    expect(workbook.cell(targetSheetId, {row: 0, col: 4})?.input).toBe("=C2");
    expect(workbook.cell(sourceSheetId, source)).toBeUndefined(); expect(workbook.dataValidation(sourceSheetId, source)).toBeNull();
    expect(workbook.sheet(sourceSheetId).conditionalFormats ?? []).toEqual([]);
    expect(getCellBorderStyle(workbook.sheet(sourceSheetId).borderEdges, source.row, source.col, "top")).toBeUndefined();
    expect(s.snapshot().clipboard).toBeNull(); expect(s.snapshot().history.undoDepth).toBe(1); const after = workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
