import {expect, it} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {serializeXlsxWorkbook, parseXlsxWorkbook} from "../index";

it("imports table cell overrides and unqualified totals without discarding definition metadata", async () => {
  const engine = new SpreadsheetEngine({persistence: null, rows: 20, cols: 5}), id = engine.getState().sheetOrder[0];
  [["Product", "Qty", "Amount"], ["Tea", "2", "6"], ["Coffee", "3", "12"]].forEach((row, r) =>
    row.forEach((input, col) => engine.setCellInput(id, r, col, input)));
  const table = engine.createTableFromRange(id, {topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 2}}, {name: "Sales"})!;
  engine.setTableTotalRow(table.id, true); engine.setTableColumnTotal(table.id, 2, "sum");
  const source = engine.createWorkbookDocument();
  source.tables![table.id].columns[2].calculatedFormula = "=[@Qty]*2";
  source.tables![table.id].columns[1].total = {function: "none", customFormula: '=COUNTIF(Sales[Qty],">0")'};
  const bytes = (await serializeXlsxWorkbook(source)).bytes, parsed = await parseXlsxWorkbook(bytes);
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, adapter = new RuntimeWorkbookXlsxAdapter(options);
  const imported = await adapter.import(bytes), importedTable = Object.values(imported.document.tables)[0];
  expect(importedTable.columns[2]).toMatchObject({calculatedFormula: "=[@Qty]*2", calculatedFormulaOverrides: {1: true, 2: true}, total: {function: "sum"},
    totalOverride: {kind: "formula", formula: "=SUBTOTAL(109,[Amount])"}});
  expect(importedTable.columns[1]).toMatchObject({total: {function: "none", customFormula: '=COUNTIF(Sales[Qty],">0")'}, totalOverride: {kind: "literal", input: "", value: null}});
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot(), importedId = imported.document.sheetOrder[0];
    expect(snapshot.cell(importedId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 6});
    expect(snapshot.cell(importedId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 12});
    expect(snapshot.cell(importedId, {row: 3, col: 2})?.value).toEqual({kind: "number", value: 18});
    expect(snapshot.cell(importedId, {row: 3, col: 1})).toBeUndefined();
    const exported = await adapter.export(imported.document), decoded = await parseXlsxWorkbook(exported.bytes);
    expect(decoded.document.sheets[importedId].cells).toEqual(parsed.document.sheets[importedId].cells);
    expect(exported.diagnostics).toContainEqual(expect.objectContaining({code: "tables-and-filters", message: expect.stringContaining("underlying total definition")}));
    expect(Object.values(decoded.document.tables!)[0].columns[1].total).toBeUndefined();
  } finally {loaded.runtime.dispose();}
});
