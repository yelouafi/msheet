import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
const values = {mode: "values" as const, operation: "none" as const, transpose: false, skipBlanks: false};
async function history(s: ReturnType<typeof create>, before: ReturnType<ReturnType<typeof create>["snapshot"]>) {
  const after = s.snapshot();
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().selection).toEqual(after.selection);
}
it("pastes the original copy-time formula result after its precedent changes", async () => {
  const s = create();
  try {
    await s.pasteText("10\t=A1*2"); s.goTo("B1"); s.copySelection();
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "25"}]});
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 50});
    s.goTo("C3"); const before = s.snapshot();
    expect(await s.pasteSpecial(values)).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})).toMatchObject({input: "20", value: {kind: "number", value: 20}});
    expect(s.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 2}, end: {row: 2, col: 2}}]);
    await history(s, before);
  } finally {s.dispose();}
});
it("pastes the original formatted French formula as a localized frozen number", async () => {
  const s = create();
  try {
    await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}});
    await s.pasteText("120000\n=A1/1,3");
    await s.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat: "#,##0.00"}}]});
    s.goTo("A2"); s.copySelection(); s.goTo("A4"); const before = s.snapshot();
    expect(await s.pasteSpecial(values)).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 3, col: 0})).toMatchObject({input: "92307,69", value: {kind: "number", value: 92307.69}});
    await history(s, before);
  } finally {s.dispose();}
});
it("translates the original formula while retaining destination text color", async () => {
  const s = create();
  try {
    await s.pasteText("10\t=A1"); s.goTo("B1"); s.copySelection();
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "Placeholder"}]});
    await s.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 2, format: {textColor: "#00aa00"}}]});
    s.goTo("C3"); const before = s.snapshot();
    expect(await s.pasteSpecial({...values, mode: "formula"})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})).toMatchObject({input: "=B3", format: {textColor: "#00aa00"}});
    await history(s, before);
  } finally {s.dispose();}
});
