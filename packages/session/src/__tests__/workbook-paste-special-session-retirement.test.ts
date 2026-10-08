import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {getCellBorderStyle} from "@msheet/core/borders";
import {createWorkbookSession, getWorkbookPasteSpecialReadModel, loadWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
type Session = ReturnType<typeof create>;
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const cell = (s: Session, row: number, col: number) => s.snapshot().workbook.cell(sheetId, {row, col});
const options = {mode: "values" as const, operation: "none" as const, transpose: false, skipBlanks: false};
async function history(s: Session, before: ReturnType<Session["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().selection).toEqual(after.selection);
}
it("reports the original entire compatible tiled target selection", async () => {
  const s = create();
  try {
    await s.pasteText("1\n2"); s.goTo("A1:A2"); s.copySelection(); s.goTo("D4:E7");
    expect(getWorkbookPasteSpecialReadModel(s.snapshot()).rangeSummary).toEqual({source: "A1:A2", target: "D4:E7"});
  } finally {s.dispose();}
});
it("transposes original formulas, skips blanks, and records one undo/redo operation", async () => {
  const s = create();
  try {
    await s.pasteText("1\t2\n=A1+10"); s.goTo("A1:B2"); s.copySelection();
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 4, input: "Previous"}, {row: 4, col: 4, input: "Keep blank target"}]});
    s.goTo("D4"); const before = s.snapshot();
    expect(await s.pasteSpecial({...options, mode: "formula", skipBlanks: true, transpose: true})).toMatchObject({status: "committed"});
    expect(cell(s, 3, 3)?.input).toBe("1"); expect(cell(s, 4, 3)?.input).toBe("2");
    expect(cell(s, 3, 4)?.input).toBe("=E3+10"); expect(cell(s, 4, 4)?.input).toBe("Keep blank target");
    expect(s.snapshot().selection.ranges).toEqual([range(3, 3, 4, 4)]); await history(s, before);
  } finally {s.dispose();}
});
it.each([["add", 12], ["subtract", 8], ["multiply", 20], ["divide", 5]] as const)("applies original %s arithmetic to durable cell values", async (operation, expected) => {
  const s = create();
  try {
    await s.pasteText("2"); s.goTo("A1"); s.copySelection();
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "10"}]});
    s.goTo("C3"); const before = s.snapshot();
    expect(await s.pasteSpecial({...options, operation})).toMatchObject({status: "committed"});
    expect(cell(s, 2, 2)?.value).toEqual({kind: "number", value: expected}); await history(s, before);
  } finally {s.dispose();}
});
it("transposes original formatting, border, conditional formula and validation-only coverage", async () => {
  const s = create();
  try {
    await s.pasteText("A\tB");
    expect(await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 1)], condition: {kind: "list", source: {kind: "literal", values: ["B"]}}, invalidBehavior: "reject", allowBlank: false}})).toMatchObject({status: "committed"});
    await s.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {bold: true, bgColor: "#ffee88"}}]});
    await s.execute({kind: "cells.borders", sheetId, writes: [{row: 0, col: 1, side: "top", style: {color: "#111827", width: 1, lineStyle: "solid"}}]});
    expect(await s.execute({kind: "conditionalFormat.create", sheetId, definition: {condition: {type: "formula", formula: '=B1="B"'}, format: {textColor: "#123456"}, ranges: [range(0, 1)]}})).toMatchObject({status: "committed"});
    s.goTo("A1:B1"); s.copySelection(); s.goTo("D4"); const beforeFormat = s.snapshot();
    expect(await s.pasteSpecial({...options, mode: "formats", transpose: true})).toMatchObject({status: "committed"});
    expect(cell(s, 3, 3)?.format?.bold).toBeUndefined();
    expect(cell(s, 4, 3)?.format).toMatchObject({bold: true, bgColor: "#ffee88"});
    expect(getCellBorderStyle(s.snapshot().workbook.sheet(sheetId).borderEdges, 4, 3, "left")).toMatchObject({color: "#111827", width: 1});
    expect(s.snapshot().workbook.sheet(sheetId).conditionalFormats).toContainEqual(expect.objectContaining({ranges: [range(4, 3)], condition: {type: "formula", formula: '=D5="B"'}}));
    await history(s, beforeFormat);
    s.goTo("D7"); const beforeValidation = s.snapshot();
    expect(await s.pasteSpecial({...options, mode: "validation", transpose: true})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.dataValidation(sheetId, {row: 6, col: 3})?.rule).toBeUndefined();
    expect(s.snapshot().workbook.dataValidation(sheetId, {row: 7, col: 3})?.rule.condition).toMatchObject({kind: "list", source: {kind: "literal", values: ["B"]}});
    await history(s, beforeValidation);
  } finally {s.dispose();}
});
it("reanchors the original conditional formula after skip-blanks removes its anchor", async () => {
  const s = create();
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "1"}]});
    expect(await s.execute({kind: "conditionalFormat.create", sheetId, definition: {condition: {type: "formula", formula: "=A1>0"}, format: {bgColor: "#ffee88"}, ranges: [range(0, 0, 1, 0)]}})).toMatchObject({status: "committed"});
    s.goTo("A1:A2"); s.copySelection(); s.goTo("C4"); const before = s.snapshot();
    expect(await s.pasteSpecial({...options, mode: "formats", skipBlanks: true})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.sheet(sheetId).conditionalFormats).toContainEqual(expect.objectContaining({ranges: [range(4, 2)], condition: {type: "formula", formula: "=C5>0"}}));
    await history(s, before);
  } finally {s.dispose();}
});
it("persists the original transposed 4/5 paste through the current document load boundary", async () => {
  const s = create();
  try {
    await s.pasteText("4\n5"); s.goTo("A1:A2"); s.copySelection(); s.goTo("D4"); const before = s.snapshot();
    expect(await s.pasteSpecial({...options, transpose: true})).toMatchObject({status: "committed"}); await history(s, before);
    const saved = JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
    const loaded = loadWorkbookSession(saved, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(cell(loaded.session, 3, 3)?.value).toEqual({kind: "number", value: 4});
      expect(cell(loaded.session, 3, 4)?.value).toEqual({kind: "number", value: 5});
      expect(loaded.session.snapshot().workbook.document()).toEqual(s.snapshot().workbook.document());
    } finally {loaded.session.dispose();}
  } finally {s.dispose();}
});
