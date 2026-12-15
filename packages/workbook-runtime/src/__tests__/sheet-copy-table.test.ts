import { expect, it } from "vitest";
import { copySheetTable } from "../features/sheet-copy-table";
import { decodeDocumentTables } from "../features/document-tables";
import { ownData } from "../internal/owned-data";
import type { AuthoredTable } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const owners = {source: {id: "s", name: "Data"}, target: {id: "copy", name: "Data (2)"},
  tables: [{from: "Sales", to: "Sales_3"}, {from: "Sales_2", to: "Sales_2_2"}], pivotIds: {}};
const table = ownData<AuthoredTable>({id: "t", name: "Sales", sheetId: "s", range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}},
  hasHeaders: true, showTotals: true, columns: [
    {id: "a", name: "Amount", index: 0, calculatedFormula: '=Data!A2+Sales_2[Amount]+LEN("Sales[Amount]")',
      calculatedFormulaOverrides: {2: true}, total: {function: "sum", customFormula: "=SUM(Sales[Amount])"},
      totalOverride: {kind: "formula", formula: "=Data!A2+Sales[Amount]"}},
    {id: "b", name: "Other", index: 1, totalOverride: {kind: "literal", value: "Data!A2", input: "Data!A2"}},
  ], filter: {hiddenRows: {}, criteria: {}, sort: {kind: "value", col: 0, order: "desc"}}});
const destination = {id: "new-t", name: "Sales_3", columnIds: {a: "new-a", b: "new-b"}};

it("copies authored table formulas and overrides while retaining coordinates and literal content", () => {
  const copied = copySheetTable(table, destination, owners, budget());
  expect(copied).toMatchObject({id: "new-t", name: "Sales_3", sheetId: "copy", range: table.range, filter: table.filter,
    columns: [{id: "new-a", calculatedFormula: '=\'Data (2)\'!A2+Sales_2_2[Amount]+LEN("Sales[Amount]")',
      calculatedFormulaOverrides: {2: true}, total: {function: "sum", customFormula: "=SUM(Sales_3[Amount])"},
      totalOverride: {kind: "formula", formula: "='Data (2)'!A2+Sales_3[Amount]"}},
    {id: "new-b", totalOverride: table.columns[1]!.totalOverride}]});
  expect(Object.isFrozen(copied.columns[0])).toBe(true);
  expect(table.columns[0]!.total!.customFormula).toBe("=SUM(Sales[Amount])");
  expect(decodeDocumentTables(JSON.parse(JSON.stringify({[copied.id]: copied})),
    {copy: {gridRows: 30, gridCols: 10, merges: {}}}, [], budget())[copied.id]).toEqual(copied);
});

it("rejects incomplete owner maps and leaves the original intact after resource failure", () => {
  expect(() => copySheetTable(table, {...destination, columnIds: {a: "new-a"}}, owners, budget())).toThrow("column identity");
  expect(() => copySheetTable(table, {...destination, columnIds: {a: "same", b: "same"}}, owners, budget())).toThrow("column identity");
  expect(() => copySheetTable(table, {...destination, name: "Other"}, owners, budget())).toThrow("table owner");
  const before = JSON.stringify(table);
  expect(() => copySheetTable(table, destination, owners,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 150})))).toThrow("maxExpressionSteps");
  expect(JSON.stringify(table)).toBe(before);
});
