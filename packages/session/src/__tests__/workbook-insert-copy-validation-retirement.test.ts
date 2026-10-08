import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const source = "sheet-1", target = "sheet-2", at = {row: 3, col: 3};
const one = (cell: {row: number; col: number}) => ({start: cell, end: cell});
async function create(input: string) {
  const s = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  await s.pasteText(input); await s.createSheet("Sheet2"); return s;
}
type Session = Awaited<ReturnType<typeof create>>;
async function list(s: Session, sheetId: string, cell: {row: number; col: number}, values: string[], invalidBehavior: "warn" | "reject", allowBlank = false) {
  expect(await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [one(cell)], condition: {kind: "list", source: {kind: "literal", values}}, invalidBehavior, allowBlank}})).toMatchObject({status: "committed"});
}
function copy(s: Session) {s.activateSheet(source); s.goTo("A1"); expect(s.copySelection()).toMatchObject({status: "copied"}); s.activateSheet(target); s.goTo("D4");}
async function history(s: Session, before: ReturnType<Session["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
}
it("surfaces the original Warned/Allowed copied-validation warning and retains reusable copy", async () => {
  const s = await create("Warned");
  try {
    await list(s, source, {row: 0, col: 0}, ["Allowed"], "warn"); copy(s); const before = s.snapshot();
    expect(await s.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "committed"});
    expect(s.snapshot().validationFeedback).toMatchObject({kind: "warning", issue: {sheetId: target, ...at}});
    expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(false);
    expect(s.snapshot().workbook.cell(target, at)?.input).toBe("Warned"); await history(s, before);
  } finally {s.dispose();}
});
it.each(["down", "right"] as const)("inserts original plain copy while shifting rich target CF/DV %s", async shift => {
  const s = await create("plain copy"), shifted = shift === "down" ? {row: 4, col: 3} : {row: 3, col: 4};
  try {
    await s.execute({kind: "cells.write", sheetId: target, writes: [{...at, input: "rich target"}]});
    expect(await s.execute({kind: "conditionalFormat.create", sheetId: target, definition: {ranges: [one(at)], condition: {type: "text", operator: "contains", value: "rich"}, format: {bold: true}}})).toMatchObject({status: "committed"});
    await list(s, target, at, ["rich target"], "warn", true);
    const cfId = s.snapshot().workbook.sheet(target).conditionalFormats![0].id, dvId = s.snapshot().workbook.sheet(target).dataValidationRules![0].id;
    copy(s); const before = s.snapshot();
    expect(await s.execute({kind: "session.insertCopiedCells", shift})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(target, at)?.input).toBe("plain copy"); expect(s.snapshot().workbook.cell(target, shifted)?.input).toBe("rich target");
    expect(s.snapshot().workbook.dataValidation(target, at)?.rule).toBeUndefined();
    expect(s.snapshot().workbook.sheet(target).conditionalFormats).toEqual([expect.objectContaining({id: cfId, ranges: [one(shifted)]})]);
    expect(s.snapshot().workbook.sheet(target).dataValidationRules).toEqual([expect.objectContaining({id: dvId, ranges: [one(shifted)]})]);
    expect(s.snapshot().clipboard).toBe(before.clipboard); await history(s, before);
  } finally {s.dispose();}
});
it.each(["down", "right"] as const)("rolls back original Blocked/Allowed insertion %s with visible copy and error feedback", async shift => {
  const s = await create("Blocked");
  try {
    await list(s, source, {row: 0, col: 0}, ["Allowed"], "reject");
    await s.execute({kind: "cells.write", sheetId: target, writes: [{...at, input: "target"}]}); copy(s); const before = s.snapshot();
    const publications: unknown[] = []; const unsubscribe = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
    try {expect(await s.execute({kind: "session.insertCopiedCells", shift})).toMatchObject({status: "rejected", code: "dataValidation"});} finally {unsubscribe();}
    const after = s.snapshot(); expect(after).toEqual({...before, validationFeedback: after.validationFeedback}); expect(after.workbook).toBe(before.workbook);
    expect(after.validationFeedback).toMatchObject({kind: "error", issue: {sheetId: target, ...at}}); expect(publications).toEqual([]);
    expect(after.clipboardOverlayVisible).toBe(true); expect(after.clipboard).toBe(before.clipboard);
    expect(after.workbook.cell(source, {row: 0, col: 0})?.input).toBe("Blocked"); expect(after.workbook.cell(target, at)?.input).toBe("target");
  } finally {s.dispose();}
});
