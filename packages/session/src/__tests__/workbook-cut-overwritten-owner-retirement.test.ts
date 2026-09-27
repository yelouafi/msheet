import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const source = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function create(cross: boolean) {
  const s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  await s.execute({kind: "sheet.rename", sheetId: source, name: "Inputs"});
  await s.pasteText("10\t20\n30\t40");
  if (cross) await s.createSheet("Report");
  return {s, target: s.snapshot().activeSheetId};
}
type Session = Awaited<ReturnType<typeof create>>["s"];
async function rule(s: Session, target: string, kind: "conditional-format" | "data-validation", ranges: ReturnType<typeof range>[], formula: string) {
  const result = kind === "conditional-format"
    ? await s.execute({kind: "conditionalFormat.create", sheetId: target, definition: {ranges, condition: {type: "formula", formula}, format: {bold: true}}})
    : await s.execute({kind: "dataValidation.create", sheetId: target, definition: {ranges, condition: {kind: "customFormula", formula, formulaAnchor: ranges[0].start}, invalidBehavior: "warn", allowBlank: true}});
  expect(result).toMatchObject({status: "committed"});
  return kind === "conditional-format" ? s.snapshot().workbook.sheet(target).conditionalFormats![0].id : s.snapshot().workbook.sheet(target).dataValidationRules![0].id;
}
function cut(s: Session, target: string, destination = "D4") {
  s.activateSheet(source); s.goTo("A1:B2"); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.activateSheet(target); s.goTo(destination);
}
async function history(s: Session, before: ReturnType<Session["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
}
it.each([false, true])("ignores the original partially referencing destination formula when overwritten (cross-sheet: %s)", async cross => {
  const {s, target} = await create(cross);
  try {
    await s.execute({kind: "cells.write", sheetId: target, writes: [{row: 3, col: 3, input: cross ? "=SUM(Inputs!A1:C2)" : "=SUM(A1:C2)"}]});
    cut(s, target); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(target, {row: 3, col: 3})?.input).toBe("10");
    expect(s.snapshot().workbook.cell(source, {row: 0, col: 0})).toBeUndefined(); await history(s, before);
  } finally {s.dispose();}
});
it.each([false, true].flatMap(cross => (["conditional-format", "data-validation"] as const).map(kind => ({cross, kind}))))("ignores the original fully overwritten $kind reference (cross-sheet: $cross)", async ({cross, kind}) => {
  const {s, target} = await create(cross);
  try {
    const id = await rule(s, target, kind, [range(3, 3, 4, 4)], cross ? "=SUM(Inputs!A1:C2)>0" : "=SUM(A1:C2)>0");
    cut(s, target); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    const sheet = s.snapshot().workbook.sheet(target);
    expect(sheet.conditionalFormats?.some(r => r.id === id) ?? false).toBe(false);
    expect(sheet.dataValidationRules?.some(r => r.id === id) ?? false).toBe(false);
    await history(s, before);
  } finally {s.dispose();}
});
const survivors = [
  {name: "multi-range outside survivor", ranges: [range(3, 3), range(7, 7)], destination: "D4"},
  {name: "partially covered destination", ranges: [range(3, 3, 3, 5)], destination: "D4"},
  {name: "destination overlapping source", ranges: [range(0, 1, 1, 1)], destination: "B1"},
];
it.each(survivors.flatMap(fixture => (["conditional-format", "data-validation"] as const).map(kind => ({...fixture, kind}))))("rejects the original $kind $name atomically", async ({ranges, destination, kind}) => {
  const {s, target} = await create(false);
  try {
    const id = await rule(s, target, kind, ranges, "=SUM(A1:C2)>0"); cut(s, target, destination); const before = s.snapshot();
    const published: unknown[] = []; const unsubscribe = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) published.push(snapshot.workbook);});
    try {expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "invalidRangeMove", owner: {kind: kind === "conditional-format" ? "conditionalFormat" : "dataValidation", sheetId: target, id}});} finally {unsubscribe();}
    expect(s.snapshot()).toBe(before); expect(published).toEqual([]); expect(s.snapshot().clipboard?.mode).toBe("cut");
  } finally {s.dispose();}
});
