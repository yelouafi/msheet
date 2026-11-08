import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = (rows = 20, cols = 10) => createWorkbookSession({rows, cols}, error => {throw error;});
type Session = ReturnType<typeof create>;
const cell = (s: Session, row: number, col: number) => s.snapshot().workbook.cell(sheetId, {row, col});
async function history(s: Session, before: ReturnType<Session["snapshot"]>["workbook"]) {
  const after = s.snapshot().workbook.document();
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
}
it("exports original displayed TSV and pastes quoted tabs, newlines and formulas", async () => {
  const s = create();
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=1+1"}, {row: 0, col: 1, input: "hello\tworld"}, {row: 1, col: 0, input: "line1\nline2"}]});
    s.goTo("A1:B2"); expect(s.copySelection()).toMatchObject({status: "copied", text: '2\t"hello\tworld"\n"line1\nline2"\t'});
    s.goTo("D4"); const before = s.snapshot().workbook;
    expect(await s.pasteText('1\t"hello\tworld"\n"line1\nline2"\t=1+1')).toMatchObject({status: "committed"});
    expect(cell(s, 3, 3)?.value).toEqual({kind: "number", value: 1}); expect(cell(s, 3, 4)?.value).toBe("hello\tworld");
    expect(cell(s, 4, 3)?.value).toBe("line1\nline2"); expect(cell(s, 4, 4)).toMatchObject({input: "=1+1", value: {kind: "number", value: 2}});
    expect(s.snapshot().selection).toEqual({activeCell: {row: 3, col: 3}, ranges: [{start: {row: 3, col: 3}, end: {row: 4, col: 4}}]});
    await history(s, before);
  } finally {s.dispose();}
});
it("clears occupied text destinations while leaving blank cells sparse and preserving formatting", async () => {
  const s = create();
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 4, input: "clear me"}]});
    await s.execute({kind: "cells.format", sheetId, writes: [{row: 4, col: 3, format: {bold: true}}]});
    s.goTo("D4"); const before = s.snapshot().workbook;
    expect(await s.pasteText("kept\t\n\tkept too")).toMatchObject({status: "committed"});
    expect(cell(s, 3, 3)?.input).toBe("kept"); expect(cell(s, 3, 4)).toBeUndefined();
    expect(cell(s, 4, 3)).toMatchObject({input: "", value: null, format: {bold: true}}); expect(cell(s, 4, 4)?.input).toBe("kept too");
    expect(s.snapshot().workbook.formats(sheetId, {start: {row: 4, col: 3}, end: {row: 4, col: 3}})).toMatchObject([{row: 4, col: 3, format: {bold: true}}]);
    await history(s, before);
  } finally {s.dispose();}
});
it("restores exact table documents when undoing an outside-table paste", async () => {
  const s = create();
  try {
    await s.pasteText("Name\nTea");
    expect(await s.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}, name: "Products"})).toMatchObject({status: "committed"});
    s.goTo("E5"); const before = s.snapshot();
    expect(await s.pasteText("outside table")).toMatchObject({status: "committed"});
    expect(cell(s, 4, 4)?.value).toBe("outside table"); expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(Object.values(before.workbook.tables)).toMatchObject([{name: "Products"}]);
    expect(s.snapshot().workbook.tables).toEqual(before.workbook.tables);
    await history(s, before.workbook);
  } finally {s.dispose();}
});
it("expands a finite internal clipboard paste beyond the current sheet with exact history", async () => {
  // Two of three columns retain finite intent under whole-axis clipboard capture.
  const s = create(2, 3);
  try {
    await s.pasteText("A1\tB1"); s.goTo("A1:B1"); s.copySelection(); s.goTo("C2"); const before = s.snapshot().workbook;
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.sheet(sheetId)).toMatchObject({rows: 2, columns: 4});
    expect(cell(s, 1, 2)?.input).toBe("A1"); expect(cell(s, 1, 3)?.input).toBe("B1");
    await history(s, before);
  } finally {s.dispose();}
});
it("exports original French decimal and boolean clipboard values", async () => {
  const s = create();
  try {
    await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}});
    await s.pasteText("1,5\t=A1+1,25\nVRAI\t"); s.goTo("A1:B2");
    const before = s.snapshot(); expect(s.copySelection()).toMatchObject({status: "copied", text: "1,5\t2,75\nVRAI\t"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
  } finally {s.dispose();}
});
it("turns original out-of-bounds shifted references into REF errors", async () => {
  const s = create();
  try {
    s.goTo("B1"); await s.pasteText("=A1"); s.copySelection(); s.goTo("A1"); const before = s.snapshot().workbook;
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(cell(s, 0, 0)).toMatchObject({input: "=#REF!", value: {kind: "error", type: "#REF!"}});
    await history(s, before);
  } finally {s.dispose();}
});
