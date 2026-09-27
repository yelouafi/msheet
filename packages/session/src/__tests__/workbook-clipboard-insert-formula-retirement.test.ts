import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import type {CellCoord, CellFormat} from "@msheet/core/types";
import {createWorkbookSession} from "../runtime";
import {FORMULA_FUNCTION_PACK} from "@msheet/formula-pack-logical";
const create = () => createWorkbookSession({rows: 12, cols: 8, formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, error => {throw error;});
type Session = ReturnType<typeof create>;
const source = {row: 0, col: 0}, outside = {row: 4, col: 4}, target = {row: 0, col: 1};
const one = (coord: CellCoord) => ({start: coord, end: coord});
const write = (s: Session, sheetId: string, coord: CellCoord, input: string) => s.execute({kind: "cells.write", sheetId, writes: [{...coord, input}]});
async function cf(s: Session, coords: CellCoord[], formula: string, format: Partial<CellFormat>) {
  expect(await s.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: coords.map(one), condition: {type: "formula", formula}, format}})).toMatchObject({status: "committed"});
}
async function dv(s: Session, coord: CellCoord, formula: string) {
  expect(await s.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [one(coord)], condition: {kind: "customFormula", formula, formulaAnchor: coord}, invalidBehavior: "warn", allowBlank: true}})).toMatchObject({status: "committed"});
}
async function history(s: Session, before: ReturnType<Session["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
}
it("preserves original surviving multi-range anchor after a cross-sheet cut", async () => {
  const s = create();
  try {
    await s.execute({kind: "sheet.create", name: "Sheet2"}); await write(s, "sheet-1", source, "1");
    await cf(s, [source, outside], "=A1=1", {bold: true});
    const id = s.snapshot().workbook.sheet("sheet-1").conditionalFormats![0].id;
    s.selectCell("sheet-1", source); s.cutSelection(); s.selectCell("sheet-2", target); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.sheet("sheet-1").conditionalFormats?.find(rule => rule.id === id)).toMatchObject({ranges: [one(outside)], condition: {type: "formula", formula: "=E5=1"}});
    expect(s.snapshot().workbook.sheet("sheet-2").conditionalFormats).toMatchObject([{ranges: [one(target)], condition: {type: "formula", formula: "=B1=1"}}]);
    await history(s, before);
  } finally {s.dispose();}
});
it("applies original insert shift before cut formula and rule relocation", async () => {
  const s = create();
  try {
    await s.execute({kind: "sheet.create", name: "Sheet2"});
    await write(s, "sheet-1", source, "=A1+Sheet2!B2"); await write(s, "sheet-1", outside, "outside"); await write(s, "sheet-2", {row: 1, col: 1}, "1");
    await dv(s, source, '=AND(A1="moved",Sheet2!B2=1)'); await dv(s, outside, "=Sheet2!B2=1");
    await cf(s, [source], '=AND(A1="moved",Sheet2!B2=1)', {bold: true});
    await cf(s, [outside], "=AND(A1=1,Sheet2!B2=1)", {italic: true}); await cf(s, [source, outside], "=A1=1", {underline: true});
    const id = s.snapshot().workbook.sheet("sheet-1").conditionalFormats!.find(rule => rule.format.underline)!.id;
    s.selectCell("sheet-1", source); s.cutSelection(); s.selectCell("sheet-2", target); const before = s.snapshot();
    expect(await s.execute({kind: "session.insertCutCells", shift: "down"})).toMatchObject({status: "committed"});
    const w = s.snapshot().workbook;
    expect(w.cell("sheet-2", {row: 2, col: 1})?.input).toBe("1"); expect(w.cell("sheet-2", target)?.input).toBe("=B1+Sheet2!B3");
    expect(w.dataValidation("sheet-2", target)?.rule.condition).toMatchObject({kind: "customFormula", formula: '=AND(B1="moved",Sheet2!B3=1)', formulaAnchor: target});
    expect(w.dataValidation("sheet-1", outside)?.rule.condition).toMatchObject({kind: "customFormula", formula: "=Sheet2!B3=1", formulaAnchor: outside});
    expect(w.sheet("sheet-2").conditionalFormats?.find(rule => rule.format.bold)?.condition).toEqual({type: "formula", formula: '=AND(B1="moved",Sheet2!B3=1)'});
    expect(w.sheet("sheet-1").conditionalFormats?.find(rule => rule.format.italic)?.condition).toEqual({type: "formula", formula: "=AND(Sheet2!B1=1,Sheet2!B3=1)"});
    expect(w.sheet("sheet-1").conditionalFormats?.find(rule => rule.id === id)).toMatchObject({ranges: [one(outside)], condition: {type: "formula", formula: "=E5=1"}});
    expect(w.sheet("sheet-2").conditionalFormats?.find(rule => rule.format.underline)?.condition).toEqual({type: "formula", formula: "=B1=1"});
    await history(s, before);
  } finally {s.dispose();}
});
it("applies original insert shift before translating copied formula and validation", async () => {
  const s = create();
  try {
    await s.execute({kind: "sheet.create", name: "Sheet2"}); await write(s, "sheet-1", source, "=Sheet2!B2"); await write(s, "sheet-2", {row: 1, col: 1}, "1");
    await dv(s, source, "=Sheet2!B2=1"); await cf(s, [source], "=Sheet2!B2=1", {bold: true});
    s.selectCell("sheet-1", source); s.copySelection(); s.selectCell("sheet-2", target); const before = s.snapshot();
    expect(await s.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "committed"});
    const w = s.snapshot().workbook;
    expect(w.cell("sheet-2", {row: 2, col: 1})?.input).toBe("1"); expect(w.cell("sheet-2", target)?.input).toBe("=Sheet2!C3");
    expect(w.dataValidation("sheet-2", target)?.rule.condition).toMatchObject({kind: "customFormula", formula: "=Sheet2!C3=1", formulaAnchor: target});
    expect(w.dataValidation("sheet-1", source)?.rule.condition).toMatchObject({kind: "customFormula", formula: "=Sheet2!B3=1", formulaAnchor: source});
    expect(w.sheet("sheet-2").conditionalFormats).toMatchObject([{condition: {type: "formula", formula: "=Sheet2!C3=1"}}]);
    expect(w.sheet("sheet-1").conditionalFormats).toMatchObject([{condition: {type: "formula", formula: "=Sheet2!B3=1"}}]);
    await history(s, before);
  } finally {s.dispose();}
});
it("rolls back the original structural shift when pasted Blocked value violates Allowed rule", async () => {
  const s = create();
  try {
    await write(s, "sheet-1", {row: 6, col: 1}, "Blocked");
    await s.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [one({row: 6, col: 1})], condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}, allowBlank: false, invalidBehavior: "reject"}});
    await write(s, "sheet-1", {row: 1, col: 1}, "shifted target"); await s.clearHistory();
    s.selectCell("sheet-1", {row: 6, col: 1}); s.copySelection(); s.selectCell("sheet-1", {row: 1, col: 1}); const before = s.snapshot();
    expect(await s.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboard?.mode).toBe("copy"); expect(s.snapshot().selection).toEqual(before.selection);
  } finally {s.dispose();}
});
