import { expect, it } from "vitest";
import type { AuthoredTable } from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralTable } from "../features/structural-table";
import { prepareStructuralTableFormulas } from "../features/structural-table-formulas";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "s", name: "Sheet1"};
const table = ownData<AuthoredTable>({id: "t", sheetId: "s", name: "Sales", hasHeaders: true, showTotals: true,
  range: {start: {row: 3, col: 1}, end: {row: 10, col: 1}}, columns: [{id: "a", name: "Amount", index: 0,
    calculatedFormula: "=A5+$C$5", total: {function: "none", customFormula: "=SUM(A5:A10)"},
    totalOverride: {kind: "formula", formula: "=D11"}}]});

it("retains generated references in calculated templates, custom totals and direct total overrides", () => {
  const source = ownData({...table, columns: [{...table.columns[0], calculatedFormula: "=Report!B6",
    total: {function: "none" as const, customFormula: "=Report!$B$6"}, totalOverride: {kind: "formula" as const, formula: "=Report!B6+1"}}]});
  const regions = [{id: "pivot", range: {start: {row: 4, col: 1}, end: {row: 7, col: 2}}, destination: {row: 4, col: 1}}];
  const result = prepareStructuralTableFormulas(source, source, host, {id: "report", name: "Report"}, "row", new AxisSplice("delete", 20, 5, 1), budget(), regions);
  expect(result.columns).toEqual(source.columns);
  expect(source.columns[0].calculatedFormula).toBe("=Report!B6");
});

it("rewrites templates and totals on relocation without copy-translating totals", () => {
  const splice = new AxisSplice("insert", 100, 2, 2);
  const geometry = prepareStructuralTable(table, "row", splice, [], budget()).table!;
  const result = prepareStructuralTableFormulas(table, geometry, host, host, "row", splice, budget());
  expect(result.columns[0]).toMatchObject({calculatedFormula: "=A7+$C$7", total: {customFormula: "=SUM(A7:A12)"}, totalOverride: {formula: "=D13"}});
  expect(table.columns[0].calculatedFormula).toBe("=A5+$C$5");
});

it("bases a template on the first surviving body instance after deleting its original anchor", () => {
  const plain = ownData({...table, columns: [{...table.columns[0], calculatedFormula: "=A5"}]});
  const splice = new AxisSplice("delete", 100, 4, 2);
  const geometry = prepareStructuralTable(plain, "row", splice, [], budget()).table!;
  const result = prepareStructuralTableFormulas(plain, geometry, host, host, "row", splice, budget());
  expect(result.columns[0].calculatedFormula).toBe("=A5");
  expect(result.columns[0].total?.customFormula).toBe("=SUM(A5:A8)");
});

it("rebases the donor template when inserted rows become the first data rows", () => {
  const splice = new AxisSplice("insert", 100, 4, 2);
  const geometry = prepareStructuralTable(table, "row", splice, [], budget()).table!;
  const result = prepareStructuralTableFormulas(table, geometry, host, host, "row", splice, budget());
  expect(result.columns[0].calculatedFormula).toBe("=A5+$C$7");
});

it("rewrites references to another sheet without moving the table basis", () => {
  const external = ownData({...table, columns: [{...table.columns[0], calculatedFormula: "=Other!A5+A5"}]});
  const splice = new AxisSplice("insert", 100, 2, 2);
  const result = prepareStructuralTableFormulas(external, external, host, {id: "other", name: "Other"}, "row", splice, budget());
  expect(result.columns[0].calculatedFormula).toBe("=Other!A7+A5");
  expect(() => prepareStructuralTableFormulas(table, table, {id: "wrong", name: "Sheet1"}, host, "row", splice, budget())).toThrow("owners");
});
