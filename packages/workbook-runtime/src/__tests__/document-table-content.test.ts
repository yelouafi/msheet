import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { decodeDocumentAuthored } from "../decode-document-authored";
import { validateDocumentTableContent } from "../features/document-table-content";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  expect((await runtime.execute({kind: "table.create", name: "Sales", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 4, col: 1}})).status).toBe("committed");
  const table = runtime.snapshot().tables["table-1"];
  expect((await runtime.execute({kind: "table.setColumnFormula", tableId: table.id, columnId: table.columns[0].id,
    formula: "=B2+$B$1", overridePolicy: "replace"})).status).toBe("committed");
  const {results: _results, ...authored} = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  return {runtime, authored};
}

it("validates exported calculated columns and preserves explicit literal, formula and cleared overrides", async () => {
  const {runtime, authored} = await fixture();
  expect(() => decodeDocumentAuthored(authored, budget())).not.toThrow();
  for (const input of ["42", "=99", ""]) {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input}]})).status).toBe("committed");
    const {results: _results, ...document} = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(document.tables["table-1"].columns[0].calculatedFormulaOverrides).toEqual({2: true});
    expect(() => decodeDocumentAuthored(document, budget())).not.toThrow();
  }
});

it("rejects missing and divergent header cells instead of silently rebuilding them", async () => {
  const {authored} = await fixture();
  for (const mutate of [
    (input: any) => {input.sheets["sheet-1"].cells = input.sheets["sheet-1"].cells.filter((cell: any) => cell.row !== 0 || cell.col !== 0);},
    (input: any) => {input.tables["table-1"].columns[0].name = "Other";},
    (input: any) => {input.sheets["sheet-1"].cells.find((cell: any) => cell.row === 0 && cell.col === 0).data.content = {kind: "formula", formula: "=1"};},
  ]) {
    const input = JSON.parse(JSON.stringify(authored)); mutate(input);
    expect(() => decodeDocumentAuthored(input, budget())).toThrow("Table header cells disagree");
  }
});

it("rejects untranslated formulas or missing cells unless the row explicitly overrides the column", async () => {
  const {authored} = await fixture();
  const cells = authored.sheets["sheet-1"].cells;
  cells.find((cell: any) => cell.row === 3 && cell.col === 0).data.content.formula = "=B2+$B$1";
  expect(() => decodeDocumentAuthored(authored, budget())).toThrow("without an override");
  authored.tables["table-1"].columns[0].calculatedFormulaOverrides = {3: true};
  expect(() => decodeDocumentAuthored(authored, budget())).not.toThrow();
  authored.sheets["sheet-1"].cells = cells.filter((cell: any) => cell.row !== 4 || cell.col !== 0);
  expect(() => decodeDocumentAuthored(authored, budget())).toThrow("without an override");
});

it("accepts recorded total overrides and bounds column traversal", async () => {
  const {runtime} = await fixture();
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 0, input: "Custom total label"}]});
  const {results: _results, ...authored} = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  expect(() => decodeDocumentAuthored(authored, budget())).not.toThrow();
  const before = runtime.read().state;
  expect(() => validateDocumentTableContent(before.document.tables, before.document.sheets, budget({maxCellReads: 1}))).toThrow("Calculation limit");
  expect(() => validateDocumentTableContent(before.document.tables, before.document.sheets, budget({maxDependencyEdges: 1}))).toThrow("Calculation limit");
  expect(runtime.read().state).toBe(before);
});
