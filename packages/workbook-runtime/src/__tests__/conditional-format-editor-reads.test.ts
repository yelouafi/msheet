import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime} from "../index";
it("normalizes draft formulas and localizes authored formulas with the captured dialect and registry", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {}), english = runtime.snapshot();
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}});
  const french = runtime.snapshot();
  expect(french.conditionalFormatFormulaInput("=SOMME(1,5;2)>3")).toEqual({canonical: "=SUM(1.5,2)>3", localized: "=SOMME(1,5;2)>3"});
  expect(french.conditionalFormatFormulaInput("=SUM(1.5,2)>3", "authored").localized).toBe("=SOMME(1,5;2)>3");
  expect(english.conditionalFormatFormulaInput("=SUM(1.5,2)>3", "authored").localized).toBe("=SUM(1.5,2)>3");
  expect(french.conditionalFormatFormulaInput("=1+").canonical).toBeNull();
  expect(french.conditionalFormatFormulaInput("=").canonical).toBeNull();
  const limited = createWorkbookRuntime({calculationLimits: {maxExpressionSteps: 2}}, () => {}).snapshot();
  expect(() => limited.conditionalFormatFormulaInput("=1+1")).toThrow();
});
it("reads Pivot measure scopes from retained cells and keeps old labels stable", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  const before = runtime.snapshot(), scope = {kind: "pivotTableValues" as const, pivotTableId: "pivot-1", measureId: "sum"};
  const expected = {scope, pivotTableName: "Sales", measureCaption: "Sum"};
  const measureCell = before.document().results.pivots["pivot-1"].layout.cells.find(cell => cell.coordinates?.measureId === "sum")!;
  expect(measureCell).toBeDefined();
  expect(before.conditionalFormatPivotScope({sheetId: "sheet-1", cell: {row: measureCell.offset.row, col: 5 + measureCell.offset.col}})).toEqual(expected);
  expect(before.conditionalFormatPivotScope(scope)).toEqual(expected);
  expect(before.conditionalFormatPivotScope({...scope, measureId: "missing"})).toBeNull();
  expect(before.conditionalFormatPivotScope({...scope, pivotTableId: "__proto__"})).toBeNull();
  expect(before.conditionalFormatPivotScope({sheetId: "sheet-1", cell: {row: 0, col: 0}})).toBeNull();
  await runtime.execute({kind: "pivot.delete", pivotIds: ["pivot-1"]});
  expect(runtime.snapshot().conditionalFormatPivotScope(scope)).toBeNull();
  expect(before.conditionalFormatPivotScope(scope)).toEqual(expected);
});
