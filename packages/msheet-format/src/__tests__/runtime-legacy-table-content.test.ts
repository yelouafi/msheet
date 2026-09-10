import {expect, it} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it.each([0, 1])("migrates native v%s table totals and calculated-column overrides losslessly", async version => {
  const engine = new SpreadsheetEngine({persistence: null, rows: 20, cols: 5}), sheetId = engine.getState().sheetOrder[0];
  [["Qty", "Amount"], ["2", "6"], ["3", "12"]].forEach((row, r) => row.forEach((input, col) => engine.setCellInput(sheetId, r, col, input)));
  const table = engine.createTableFromRange(sheetId, {topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 1}}, {name: "Sales"})!;
  engine.setTableTotalRow(table.id, true); engine.setTableColumnTotal(table.id, 1, "sum");
  const source = engine.createWorkbookDocument(); source.tables![table.id].columns[1].calculatedFormula = "=[@Qty]*2";
  const original = JSON.stringify(source), options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, adapter = new RuntimeMsheetFormatAdapter(options);
  const bytes = new TextEncoder().encode(JSON.stringify({format: "msheet", version, [version === 0 ? "workbook" : "document"]: source}));
  const imported = await adapter.import(bytes), loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot();
    for (const [row, value] of [[1, 6], [2, 12], [3, 18]]) expect(snapshot.cell(sheetId, {row, col: 1})?.value).toEqual({kind: "number", value});
    expect(imported.document.tables[table.id].columns[1]).toMatchObject({calculatedFormula: "=[@Qty]*2", calculatedFormulaOverrides: {1: true, 2: true},
      total: {function: "sum"}, totalOverride: {kind: "formula", formula: "=SUBTOTAL(109,[Amount])"}});
    expect((await adapter.import((await adapter.export(imported.document)).bytes)).document).toEqual(imported.document);
  } finally {loaded.runtime.dispose();}
  expect(JSON.stringify(source)).toBe(original);
});
