import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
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
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 20});
    expect(s.snapshot().workbook.cellEditorInput(sheetId, {row: 2, col: 2})).toBe("20");
    expect(s.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 2}, end: {row: 2, col: 2}}]);
    await history(s, before);
  } finally {s.dispose();}
});
it("pastes the original formatted French formula as an exact value with localized editor text", async () => {
  const s = create();
  try {
    await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}});
    await s.pasteText("120000\n=A1/1,3");
    await s.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat: "#,##0.00"}}]});
    s.goTo("A2"); s.copySelection(); s.goTo("A4"); const before = s.snapshot();
    expect(await s.pasteSpecial(values)).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 3, col: 0})?.value).toEqual({kind: "number", value: 92307.6923076923});
    expect(s.snapshot().workbook.cellEditorInput(sheetId, {row: 3, col: 0})).toBe("92307,6923076923");
    expect(s.snapshot().workbook.cell(sheetId, {row: 3, col: 0})?.source).toBeUndefined();
    await history(s, before);
  } finally {s.dispose();}
});

it.each([
  {formula: "=0.5", value: 0.5, editor: "0,5"},
  {formula: "=45293", value: 45293, editor: "45293"},
  {formula: "=45293.125", value: 45293.125, editor: "45293,125"},
  {formula: "=0.12345", value: 0.12345, editor: "0,12345"},
  {formula: "=1234567.891", value: 1234567.891, editor: "1234567,891"},
  {formula: '="001"', value: "001", editor: "'001"},
  {formula: '="=abc"', value: "=abc", editor: "'=abc"},
  {formula: "=TRUE", value: true, editor: "VRAI"},
])("Paste Special Values editor round trip in French preserves $formula", async ({formula, value, editor}) => {
  const s = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    await s.pasteText(formula); s.goTo("A1"); s.copySelection();
    await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
    s.goTo("C3"); const before = s.snapshot();
    expect(await s.pasteSpecial(values)).toMatchObject({status: "committed"});
    const expected = typeof value === "number" ? {kind: "number", value} : value;
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.value).toEqual(expected);
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.source).toBeUndefined();
    await history(s, before);
    s.beginEdit();
    expect(s.snapshot().editing?.input).toBe(editor);
    expect(await s.commitEdit()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.value).toEqual(expected);
  } finally {s.dispose();}
});

it("French Paste Special Values stays numeric through editing and Replace and contributes to SUM", async () => {
  const s = createWorkbookSession({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    await s.pasteText("=1/2"); s.goTo("A1"); s.copySelection();
    await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
    s.goTo("C3");
    expect(await s.pasteSpecial(values)).toMatchObject({status: "committed"});
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 2, input: "=SOMME(C3)"}]});
    s.beginEdit(); expect(s.snapshot().editing?.input).toBe("0,5");
    expect(await s.commitEdit()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 0.5});
    expect(s.snapshot().workbook.cell(sheetId, {row: 3, col: 2})?.value).toEqual({kind: "number", value: 0.5});
    // Paste again so Replace exercises a source-less literal independently of F2.
    expect(await s.pasteSpecial(values)).toMatchObject({status: "committed"});
    const range = {start: {row: 2, col: 2}, end: {row: 2, col: 2}};
    const replacements = s.snapshot().workbook.findReplacements({sheetId, range, query: "5", replacement: "5"});
    expect(replacements).toHaveLength(1);
    expect(replacements[0]).toMatchObject({input: "0,5", count: 0, match: {input: "0.5"}});
    expect(await s.replaceAll({query: "5", replacement: "5", range})).toEqual({ok: true, replacementCount: 0});
    expect(await s.replaceAll({query: "5", replacement: "50", range})).toEqual({ok: true, replacementCount: 1});
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 0.5});
    expect(s.snapshot().workbook.cell(sheetId, {row: 3, col: 2})?.value).toEqual({kind: "number", value: 0.5});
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
