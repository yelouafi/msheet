import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { createWorkbookRuntime } from "../index";
const sheetId = "sheet-1", cell = {row: 0, col: 0};
it("localizes editor formulas using captured settings without changing canonical source", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "=SUM(1.5,2)"}]});
  const english = runtime.snapshot();
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
  const french = runtime.snapshot();
  expect(french.cellEditorInput(sheetId, cell)).toBe("=SOMME(1,5;2)");
  expect(french.cell(sheetId, cell)?.input).toBe("=SUM(1.5,2)");
  expect(english.cellEditorInput(sheetId, cell)).toBe("=SUM(1.5,2)");
  expect(() => french.cellEditorInput("missing", cell)).toThrow();
});
it("localizes literals and preserves empty and quoted text inputs", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {...cell, input: "12.50%"}, {row: 1, col: 0, input: "TRUE"}, {row: 2, col: 0, input: "'=SUM(1,2)"},
  ]});
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
  expect(runtime.snapshot().cellEditorInput(sheetId, cell)).toBe("12,50%");
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 1, col: 0})).toBe("VRAI");
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 2, col: 0})).toBe("'=SUM(1,2)");
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 3, col: 0})).toBe("");
});

it("presents generated numeric PivotTable values in the formula bar without authoring input", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 15}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "12.5"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const english = runtime.snapshot();
  expect(english.cellEditorInput(sheetId, {row: 6, col: 6})).toBe("12.5");
  expect(english.cell(sheetId, {row: 6, col: 6})?.input).toBe("");
  expect(english.cellEditorInput(sheetId, {row: 6, col: 5})).toBe("East");
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " "}});
  const french = runtime.snapshot(), beforeRead = french.document();
  expect(french.cellEditorInput(sheetId, {row: 6, col: 6})).toBe("12,5");
  expect(english.cellEditorInput(sheetId, {row: 6, col: 6})).toBe("12.5");
  expect(french.document()).toEqual(beforeRead);
  runtime.dispose();
});

it("escapes generated text in the formula bar only when it would otherwise parse as a number, boolean or formula", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 15}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Channel"}, {row: 0, col: 1, input: "Sales"},
    {row: 1, col: 0, input: "'123"}, {row: 1, col: 1, input: "1"},
    {row: 2, col: 0, input: "'=x"}, {row: 2, col: 1, input: "2"},
    {row: 3, col: 0, input: "'TRUE"}, {row: 3, col: 1, input: "3"},
    {row: 4, col: 0, input: "Web"}, {row: 4, col: 1, input: "4"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 10, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}, fieldIds: ["channel", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["channel"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const snapshot = runtime.snapshot();
  const labels = [11, 12, 13, 14].map((row) => [snapshot.cell(sheetId, {row, col: 5})?.value, snapshot.cellEditorInput(sheetId, {row, col: 5})]);
  expect(labels).toHaveLength(4);
  expect(labels).toEqual(expect.arrayContaining([["123", "'123"], ["=x", "'=x"], ["TRUE", "'TRUE"], ["Web", "Web"]]));
  runtime.dispose();
});

it("presents spill-child values without replacing their anchor formula or authoring input", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '={1.5,2.5;TRUE,"=text";"plain","7"}'}]});
  const english = runtime.snapshot(), before = english.document();
  expect(english.cellEditorInput(sheetId, {row: 0, col: 0})).toBe('={1.5,2.5;TRUE,"=text";"plain","7"}');
  expect(english.cellEditorInput(sheetId, {row: 0, col: 1})).toBe("2.5");
  expect(english.cellEditorInput(sheetId, {row: 1, col: 0})).toBe("TRUE");
  expect(english.cellEditorInput(sheetId, {row: 1, col: 1})).toBe("'=text");
  expect(english.cellEditorInput(sheetId, {row: 2, col: 0})).toBe("plain");
  expect(english.cellEditorInput(sheetId, {row: 2, col: 1})).toBe("'7");
  expect(english.cell(sheetId, {row: 0, col: 1})?.input).toBe("");
  expect(english.document()).toEqual(before);
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
  const french = runtime.snapshot();
  expect(french.cellEditorInput(sheetId, {row: 0, col: 1})).toBe("2,5");
  expect(french.cellEditorInput(sheetId, {row: 1, col: 0})).toBe("VRAI");
  expect(english.cellEditorInput(sheetId, {row: 0, col: 1})).toBe("2.5");
  runtime.dispose();
});

it("keeps generated numeric editor inputs canonical at formula-text boundaries", async () => {
 const runtime = createWorkbookRuntime({}, () => {});
 try {
  expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '={0,1E20,1E-7}'}]})).toMatchObject({status: "committed"});
  const snapshot = runtime.snapshot();
  expect(snapshot.cellEditorInput(sheetId, {row: 0, col: 1})).toBe("1e20");
  expect(snapshot.cellEditorInput(sheetId, {row: 0, col: 2})).toBe("1e-7");
  expect(snapshot.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1E20});
  expect(snapshot.cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 1E-7});
 } finally {runtime.dispose();}
});
