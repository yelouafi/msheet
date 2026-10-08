import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
const one = (row: number, col: number) => ({start: {row, col}, end: {row, col}});
async function history(s: ReturnType<typeof create>, before: ReturnType<ReturnType<typeof create>["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(s.snapshot().clipboard).toBe(before.clipboard);
}
it("renames original explicit self qualifiers before translating inserted copy formula owners", async () => {
  const s = create();
  try {
    await s.execute({kind: "sheet.rename", sheetId, name: "Copy Origin"});
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "='Copy Origin'!E5"}, {row: 0, col: 1, input: "20"}, {row: 4, col: 4, input: "10"}, {row: 4, col: 5, input: "lane peer"}]});
    expect(await s.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}], condition: {type: "formula", formula: "='Copy Origin'!E5>0"}, format: {bold: true}}})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [one(0, 0)], condition: {kind: "customFormula", formula: "='Copy Origin'!E5>0", formulaAnchor: {row: 0, col: 0}}, invalidBehavior: "allow", allowBlank: true}})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [one(0, 1)], condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "formula", formula: "='Copy Origin'!E5"}, formulaAnchor: {row: 0, col: 1}}, invalidBehavior: "allow", allowBlank: true}})).toMatchObject({status: "committed"});
    s.goTo("A1:B1"); expect(s.copySelection()).toMatchObject({status: "copied"});
    const capture = s.snapshot().clipboard, exported = s.exportClipboardDocuments();
    expect(exported![0].sheet.name).toBe("Copy Origin");
    await s.execute({kind: "sheet.rename", sheetId, name: "Renamed Origin"}); s.goTo("E5"); const before = s.snapshot();
    expect(await s.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("='Renamed Origin'!E6");
    expect(s.snapshot().workbook.cell(sheetId, {row: 4, col: 4})?.input).toBe("='Renamed Origin'!I10");
    expect(s.snapshot().workbook.cell(sheetId, {row: 5, col: 4})?.input).toBe("10");
    expect(s.snapshot().workbook.cell(sheetId, {row: 5, col: 5})?.input).toBe("lane peer");
    expect(s.snapshot().workbook.dataValidation(sheetId, {row: 4, col: 4})?.rule.condition).toMatchObject({kind: "customFormula", formula: "='Renamed Origin'!I10>0", formulaAnchor: {row: 4, col: 4}});
    expect(s.snapshot().workbook.dataValidation(sheetId, {row: 4, col: 5})?.rule.condition).toMatchObject({kind: "number", operand: {kind: "formula", formula: "='Renamed Origin'!I10"}, formulaAnchor: {row: 4, col: 5}});
    expect(s.snapshot().workbook.sheet(sheetId).conditionalFormats).toContainEqual(expect.objectContaining({ranges: [{start: {row: 4, col: 4}, end: {row: 4, col: 5}}], condition: {type: "formula", formula: "='Renamed Origin'!I10>0"}}));
    expect(s.snapshot().clipboard).toBe(capture); expect(s.exportClipboardDocuments()).toEqual(exported); await history(s, before);
  } finally {s.dispose();}
});
it.each(["down", "right"] as const)("preserves original overlapping rich source when insertion shifts it %s", async shift => {
  const s = create(), source = shift === "down" ? {row: 5, col: 2} : {row: 2, col: 5}, shifted = shift === "down" ? {row: 6, col: 2} : {row: 2, col: 6};
  const data = {input: "overlapping copy source", format: {bold: true}, note: {author: "Ada", text: "overlap source"}};
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{...source, input: data.input}]});
    await s.execute({kind: "cells.format", sheetId, writes: [{...source, format: data.format}]});
    await s.execute({kind: "cells.annotate", sheetId, writes: [{...source, note: data.note}]});
    s.selectCell(sheetId, source); expect(s.copySelection()).toMatchObject({status: "copied"}); s.goTo("C3"); const before = s.snapshot();
    expect(await s.execute({kind: "session.insertCopiedCells", shift})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})).toMatchObject(data);
    expect(s.snapshot().workbook.cell(sheetId, shifted)).toMatchObject(data);
    expect(s.snapshot().workbook.cell(sheetId, source)).toBeUndefined();
    expect(s.snapshot().clipboard).toBe(before.clipboard); await history(s, before);
  } finally {s.dispose();}
});
