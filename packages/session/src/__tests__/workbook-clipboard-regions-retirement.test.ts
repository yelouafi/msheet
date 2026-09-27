import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {getCellBorderStyle} from "@msheet/core/borders";
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
type Session = ReturnType<typeof create>;
const cell = (s: Session, row: number, col: number) => s.snapshot().workbook.cell(sheetId, {row, col});
const disjoint = (s: Session) => s.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [0, 2].map(col => ({start: {row: 0, col}, end: {row: 0, col}}))});
async function source(s: Session, destination: boolean) {
  await s.pasteText("10\t=A1+C1\t30");
  await s.execute({kind: "cells.borders", sheetId, writes: [{row: 0, col: 1, side: "top", style: {color: "#dc2626", lineStyle: "solid", width: 2}}]});
  if (destination) {
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "=A3+C3"}]});
    await s.execute({kind: "cells.borders", sheetId, writes: [{row: 2, col: 1, side: "top", style: {color: "#2563eb", lineStyle: "dashed", width: 1}}]});
  }
  await s.clearHistory();
}
it("copies disjoint cells without capturing or overwriting the formula and border in their gap", async () => {
  const s = create();
  try {
    await source(s, true); disjoint(s); expect(s.copySelection()).toMatchObject({status: "copied", text: "10\t\t30"});
    const captures = s.exportClipboardDocuments()!;
    expect(captures).toHaveLength(2);
    for (const capture of captures) {
      expect(capture.sheet.borderEdges ?? {}).toEqual({});
      expect(capture.sheet.cells).toHaveLength(1);
    }
    expect(captures.map(capture => capture.range)).toEqual([0, 2].map(col => ({start: {row: 0, col}, end: {row: 0, col}})));
    const before = s.snapshot().workbook.document(); s.goTo("A3");
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(cell(s, 2, 0)?.input).toBe("10"); expect(cell(s, 2, 2)?.input).toBe("30");
    expect(cell(s, 2, 1)).toMatchObject({input: "=A3+C3", value: {kind: "number", value: 40}});
    expect(cell(s, 0, 1)).toMatchObject({input: "=A1+C1", value: {kind: "number", value: 40}});
    expect(getCellBorderStyle(s.snapshot().workbook.sheet(sheetId).borderEdges, 2, 1, "top")).toMatchObject({color: "#2563eb", lineStyle: "dashed", width: 1});
    expect(getCellBorderStyle(s.snapshot().workbook.sheet(sheetId).borderEdges, 0, 1, "top")).toMatchObject({color: "#dc2626", lineStyle: "solid", width: 2});
    expect(s.snapshot().selection.ranges).toEqual([0, 2].map(col => ({start: {row: 2, col}, end: {row: 2, col}})));
    const after = s.snapshot().workbook.document(); expect(s.snapshot().history.undoDepth).toBe(1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
it("rejects an empty disjoint cut without changing gaps, borders, revision or history", async () => {
  const s = create();
  try {
    await source(s, false); const before = s.snapshot(); disjoint(s);
    expect(s.cutSelection()).toMatchObject({status: "rejected", code: "clipboardSelection"});
    expect(s.snapshot().clipboard).toBeNull(); s.goTo("A3");
    expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "clipboardEmpty"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(cell(s, 2, 0)).toBeUndefined(); expect(cell(s, 2, 2)).toBeUndefined();
    await s.undo(); await s.redo();
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
  } finally {s.dispose();}
});
it.each(["copy", "cut"] as const)("inserts original %s cells with shifted and moved references and exact history", async mode => {
  const s = create();
  try {
    await s.pasteText(mode === "copy" ? "10\t\t=A1\t\tCopied\n20" : "10\t\t=A1*2\t=C1\t=A1\n20");
    s.goTo(mode === "copy" ? "E1" : "C1"); mode === "copy" ? s.copySelection() : s.cutSelection(); s.goTo("A1");
    const before = s.snapshot().workbook.document();
    expect(await s.execute({kind: mode === "copy" ? "session.insertCopiedCells" : "session.insertCutCells", shift: "down"})).toMatchObject({status: "committed"});
    expect(cell(s, 1, 0)?.value).toEqual({kind: "number", value: 10}); expect(cell(s, 2, 0)?.value).toEqual({kind: "number", value: 20});
    if (mode === "copy") {
      expect(cell(s, 0, 0)?.value).toBe("Copied");
      expect(cell(s, 0, 2)).toMatchObject({input: "=A2", value: {kind: "number", value: 10}});
    } else {
      expect(cell(s, 0, 0)).toMatchObject({input: "=A2*2", value: {kind: "number", value: 20}});
      expect(cell(s, 0, 2)).toBeUndefined();
      expect(cell(s, 0, 3)).toMatchObject({input: "=A1", value: {kind: "number", value: 20}});
      expect(cell(s, 0, 4)).toMatchObject({input: "=A2", value: {kind: "number", value: 10}});
      expect(s.snapshot().clipboard).toBeNull();
    }
    expect(s.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]);
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
it("translates original relative references while retaining row and column absolutes", async () => {
  const s = create();
  try {
    await s.pasteText("10\t20\n30"); s.goTo("D4"); await s.pasteText("=A1+$A1+A$1+$A$1"); s.copySelection(); s.goTo("E5");
    const before = s.snapshot().workbook.document(); expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(cell(s, 4, 4)).toMatchObject({input: "=B2+$A2+B$1+$A$1", value: {kind: "number", value: 60}});
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
