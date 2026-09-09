import {expect, it} from "vitest";
import {parseRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {SpreadsheetEngine, createPivotRangeSource} from "@msheet/workbook";
import {serializeXlsxWorkbook, parseXlsxWorkbook} from "../index";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const evaluation = {time: 1000, randomSeed: 42};
it("recalculates imported formulas into a strictly reloadable runtime document", async () => {
  const engine = new SpreadsheetEngine({persistence: null});
  const id = engine.getState().sheetOrder[0];
  engine.setCellInput(id, 0, 0, "10"); engine.setCellInput(id, 1, 0, "=SUM(A1,2)");
  engine.setCellInput(id, 2, 0, "=1/0");
  const source = engine.createWorkbookDocument(); source.sheets[id].cells["1,0"].value = {kind: "number", value: 999};
  const imported = await parseRuntimeXlsxWorkbook((await serializeXlsxWorkbook(source)).bytes, options, evaluation);
  const importedId = imported.document.sheetOrder[0];
  expect(imported.document.sheets[importedId].cells.find(cell => cell.row === 1)?.data.content).toEqual({kind: "formula", formula: "=SUM(A1,2)"});
  expect(imported.document.results.cells[importedId].find(cell => cell.row === 1)?.data.value).toEqual({kind: "number", value: 12});
  expect(imported.document.results.cells[importedId].find(cell => cell.row === 2)?.data.value).toMatchObject({kind: "error", type: "#DIV/0!"});
  expect(imported.document.results.evaluation).toEqual(evaluation);
  expect(loadWorkbookRuntime(imported.document, options, () => {}).status).toBe("loaded");
});

it("rebuilds an imported Pivot and preserves its owners in a reloadable document", async () => {
  const engine = new SpreadsheetEngine({persistence: null, rows: 20, cols: 10});
  const id = engine.getState().sheetOrder[0];
  engine.setCellInput(id, 0, 0, "Amount"); engine.setCellInput(id, 1, 0, "10");
  engine.addPivotSource(createPivotRangeSource({id: "source", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]}));
  expect(engine.createPivotTable({name: "Report", sourceId: "source", sheetId: id, anchor: {row: 0, col: 5},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}}).ok).toBe(true);
  const bytes = (await serializeXlsxWorkbook(engine.createWorkbookDocument())).bytes;
  const decoded = await parseXlsxWorkbook(bytes), imported = await parseRuntimeXlsxWorkbook(bytes, options, evaluation);
  expect(Object.keys(imported.document.pivotTables)).toEqual(Object.keys(decoded.document.pivotTables!));
  const pivot = Object.values(imported.document.pivotTables)[0];
  expect(pivot).toMatchObject({name: "Report", anchor: {row: 0, col: 5}});
  expect(imported.document.results.pivots[pivot.id].sourceSnapshot.records).toHaveLength(1);
  expect(Object.values(imported.document.results.pivots[pivot.id].sourceSnapshot.records[0])).toContainEqual({kind: "number", value: 10});
  expect(loadWorkbookRuntime(imported.document, options, () => {}).status).toBe("loaded");
});
