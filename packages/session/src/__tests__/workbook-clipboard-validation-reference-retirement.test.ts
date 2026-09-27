import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
type Session = ReturnType<typeof create>;
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const rule = (s: Session, row: number, col: number) => s.snapshot().workbook.dataValidation(sheetId, {row, col})?.rule;
const write = (s: Session, row: number, col: number, input: string) => s.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
async function history(s: Session, before: ReturnType<Session["snapshot"]>) {
  const after = s.snapshot();
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
}
async function numeric(s: Session, twoRows = false) {
  expect(await s.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [range(0, 0, twoRows ? 1 : 0)], allowBlank: false, invalidBehavior: "reject",
    condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=B1"}, formulaAnchor: {row: 0, col: 0}},
  }})).toMatchObject({status: "committed"});
}
it("clips the original Allowed rule and replaces Other validation before writing", async () => {
  const s = create();
  try {
    await s.pasteText("Allowed\nAllowed");
    await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0, 1)], condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}, allowBlank: false, invalidBehavior: "reject"}});
    s.goTo("A1"); s.copySelection();
    expect(s.exportClipboardDocuments()![0].sheet.dataValidationRules![0].ranges).toEqual([range(0, 0)]);
    await write(s, 3, 3, "Other");
    await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(3, 3)], condition: {kind: "list", source: {kind: "literal", values: ["Other"]}}, allowBlank: false, invalidBehavior: "reject"}});
    s.goTo("D4"); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 3, col: 3})?.input).toBe("Allowed");
    expect(rule(s, 3, 3)?.condition).toEqual({kind: "list", source: {kind: "literal", values: ["Allowed"]}});
    expect(rule(s, 1, 0)).toBeDefined(); await history(s, before);
  } finally {s.dispose();}
});
it("reanchors the original clipped formula on copy and preserves external references on cut", async () => {
  const s = create();
  try {
    await write(s, 0, 1, "3"); await write(s, 1, 1, "4"); await numeric(s, true);
    expect(await write(s, 0, 0, "3")).toMatchObject({status: "committed"});
    expect(await write(s, 1, 0, "4")).toMatchObject({status: "committed"});
    s.goTo("A2"); s.copySelection(); await write(s, 0, 4, "4"); s.goTo("D1"); const beforeCopy = s.snapshot();
    expect(await s.pasteSpecial({mode: "validation", operation: "none", transpose: false, skipBlanks: false})).toMatchObject({status: "committed"});
    expect(rule(s, 0, 3)?.condition).toMatchObject({operand: {kind: "formula", formula: "=E1"}, formulaAnchor: {row: 0, col: 3}});
    await history(s, beforeCopy);
    expect(await write(s, 0, 3, "4")).toMatchObject({status: "committed"});
    const beforeRejected = s.snapshot();
    expect(await write(s, 0, 3, "3")).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(s.snapshot().workbook).toBe(beforeRejected.workbook); expect(s.snapshot().history).toEqual(beforeRejected.history);
    s.goTo("A1"); s.cutSelection(); s.goTo("D3"); const beforeCut = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(rule(s, 2, 3)?.condition).toMatchObject({operand: {kind: "formula", formula: "=B1"}, formulaAnchor: {row: 2, col: 3}});
    await history(s, beforeCut);
  } finally {s.dispose();}
});
it.each([false, true])("rewrites original validation references when the rule moves with its precedent: %s", async moveRule => {
  const s = create();
  try {
    await write(s, 0, 1, "3"); await numeric(s); expect(await write(s, 0, 0, "3")).toMatchObject({status: "committed"});
    s.goTo(moveRule ? "A1:B1" : "B1"); s.cutSelection(); s.goTo("D1"); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(rule(s, 0, moveRule ? 3 : 0)?.condition).toMatchObject({operand: {kind: "formula", formula: moveRule ? "=E1" : "=D1"}, formulaAnchor: {row: 0, col: moveRule ? 3 : 0}});
    if (!moveRule) {
      const pasted = s.snapshot();
      expect(await write(s, 0, 0, "2")).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(s.snapshot().workbook).toBe(pasted.workbook); expect(s.snapshot().history).toEqual(pasted.history);
    }
    await history(s, before);
  } finally {s.dispose();}
});
