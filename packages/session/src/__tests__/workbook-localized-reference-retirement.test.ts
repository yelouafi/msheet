import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";
import {createWorkbookSession, type WorkbookSession} from "../runtime";
const sessions: WorkbookSession[] = [];
afterEach(() => sessions.splice(0).forEach(session => session.dispose()));
async function setup(localized: boolean) {
  const s = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: [aggregates, logical]}, error => {throw error;}); sessions.push(s);
  if (localized) await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}});
  return s;
}
async function commitAndVerify(s: WorkbookSession, sheetId: string, col: number, formula: string, value: number) {
  s.finishFormulaReference(); const before = s.snapshot();
  expect((await s.commitEdit())?.status).toBe("committed");
  const after = s.snapshot();
  expect(after.editing).toBeNull();
  expect(after.workbook.cell(sheetId, {row: 0, col})).toMatchObject({input: formula, value: {kind: "number", value}});
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  s.activateSheet(sheetId); s.goTo(col === 0 ? "A1" : "C1"); s.beginEdit();
  expect(s.snapshot().editing?.input).toBe(before.editing?.input);
  expect((await s.commitEdit())?.status).toBe("unchanged"); expect(s.snapshot().history).toEqual(after.history);
}
it.each([
  {localized: false, name: "Input Data", reference: "'Input Data'!A1"},
  {localized: false, name: "O'Brien Data", reference: "'O''Brien Data'!A1"},
  {localized: true, name: "Input Data", reference: "'Input Data'!A1"},
  {localized: true, name: "O'Brien Data", reference: "'O''Brien Data'!A1"},
])("preserves the edit owner and quoted reference across sheet switches: $name / $localized", async ({localized, name, reference}) => {
  const s = await setup(localized);
  await s.execute({kind: "sheet.rename", sheetId: "sheet-1", name}); await s.pasteText("50"); await s.createSheet("Report");
  const initial = localized ? "=SI(1;SOMME();0)" : "=";
  const before = s.snapshot(); s.beginEdit(initial);
  if (localized) s.setEditSelection(initial.indexOf(")"), initial.indexOf(")"));
  s.activateSheet("sheet-1");
  expect(s.snapshot().editing?.sheetId).toBe("sheet-2");
  expect(s.pickFormulaReference("sheet-1", {row: 0, col: 0})).toBe(true);
  expect(s.snapshot().editing?.input).toBe(localized ? `=SI(1;SOMME(${reference});0)` : `=${reference}`);
  expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toBe(before.history);
  s.finishFormulaReference(); s.activateSheet("sheet-2");
  await commitAndVerify(s, "sheet-2", 0, localized ? `=IF(1,SUM(${reference}),0)` : `=${reference}`, 50);
  expect(s.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 50});
});
it("inserts a localized mid-formula reference without changing surrounding nested calls", async () => {
  const s = await setup(true);
  await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}, {row: 1, col: 1, input: "42"}]});
  s.goTo("C1"); const input = "=SI(A1>0;SOMME();0)"; s.beginEdit(input); s.setEditSelection(input.indexOf(")"), input.indexOf(")"));
  expect(s.pickFormulaReference("sheet-1", {row: 1, col: 1})).toBe(true);
  expect(s.snapshot().editing?.input).toBe("=SI(A1>0;SOMME(B2);0)");
  await commitAndVerify(s, "sheet-1", 2, "=IF(A1>0,SUM(B2),0)", 42);
});
it("uses an exact named range when extending a reference inside a localized nested call", async () => {
  const s = await setup(true); await s.pasteText("10\n15");
  await s.execute({kind: "name.setRange", name: "Sales", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 1, col: 0}});
  s.goTo("C1"); const input = "=SI(1;SOMME();0)"; s.beginEdit(input); s.setEditSelection(input.indexOf(")"), input.indexOf(")"));
  expect(s.pickFormulaReference("sheet-1", {row: 0, col: 0})).toBe(true);
  expect(s.pickFormulaReference("sheet-1", {row: 1, col: 0}, true)).toBe(true);
  expect(s.snapshot().editing?.input).toBe("=SI(1;SOMME(Sales);0)");
  await commitAndVerify(s, "sheet-1", 2, "=IF(1,SUM(Sales),0)", 25);
});
