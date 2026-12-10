import fixture1 from "./fixtures/import-pivot-owners.json";
import fixture0 from "./fixtures/import-stale-formula-cache.json";
import {decodeBase64} from "../binary-base64";
import {expect, it} from "vitest";
import {parseRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
import {CALCULATION_SEMANTICS_VERSION, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {parseXlsxWorkbook} from "../index";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const evaluation = {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42};
it("recalculates imported formulas into a strictly reloadable runtime document", async () => {
  const bytes = decodeBase64(fixture0.base64)!;
  const decoded = await parseXlsxWorkbook(bytes);
  expect(decoded.document.sheets[decoded.document.sheetOrder[0]].cells["1,0"].value).toEqual({kind: "number", value: 999});
  const imported = await parseRuntimeXlsxWorkbook(bytes, options, evaluation);
  const importedId = imported.document.sheetOrder[0];
  expect(imported.document.sheets[importedId].cells.find(cell => cell.row === 1)?.data.content).toEqual({kind: "formula", formula: "=SUM(A1,2)"});
  expect(imported.document.results.cells[importedId].find(cell => cell.row === 1)?.data.value).toEqual({kind: "number", value: 12});
  expect(imported.document.results.cells[importedId].find(cell => cell.row === 2)?.data.value).toMatchObject({kind: "error", type: "#DIV/0!"});
  expect(imported.document.results.evaluation).toEqual({...evaluation, calculationSemantics: CALCULATION_SEMANTICS_VERSION});
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});

it("rebuilds an imported Pivot and preserves its owners in a reloadable document", async () => {
  const bytes = decodeBase64(fixture1.base64)!;
  const decoded = await parseXlsxWorkbook(bytes), imported = await parseRuntimeXlsxWorkbook(bytes, options, evaluation);
  expect(Object.keys(imported.document.pivotTables)).toEqual(Object.keys(decoded.document.pivotTables!));
  const pivot = Object.values(imported.document.pivotTables)[0];
  expect(pivot).toMatchObject({name: "Report", anchor: {row: 0, col: 5}});
  expect(imported.document.results.pivots[pivot.id].sourceSnapshot.records).toHaveLength(1);
  expect(Object.values(imported.document.results.pivots[pivot.id].sourceSnapshot.records[0])).toContainEqual({kind: "number", value: 10});
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});

it("yields once per XLSX preparation phase on multiple sheets and propagates cancellation", async () => {
  const {writeXlsx} = await import("@msheet/xlsx");
  const sheet = {visibility: "visible" as const, showGridlines: true, frozenRows: 0, frozenColumns: 0,
    columns: [], rows: [], merges: [], cells: Array.from({length: 2050}, (_, row) => ({row, col: 0,
      formula: {kind: "ordinary" as const, expression: "3+4"}, value: {kind: "number" as const, value: 7}}))};
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [{...sheet, name: "First"}, {...sheet, name: "Second"}]});
  const phases: string[] = [], yielded: string[] = []; let phase = "";
  const result = await parseRuntimeXlsxWorkbook(bytes, options, evaluation, {onProgress(value) {phase = value; phases.push(value);}, async yieldControl() {yielded.push(phase);}});
  expect(result).toEqual(await parseRuntimeXlsxWorkbook(bytes, options, evaluation));
  expect(phases).toEqual(["xlsxUnzip", "xlsxParse", "mapDecodedXlsxWorkbook", "formulaMapping", "mapAuthoredCells", "attributeFilterVisibility", "decodeAuthored", "formulaCalculation", "exportDocument", "reconstructResults", "formulaCalculation", "reconstructResults"]);
  expect([...new Set(yielded)]).toEqual(["xlsxUnzip", "xlsxParse", "mapDecodedXlsxWorkbook", "formulaMapping", "mapAuthoredCells", "attributeFilterVisibility", "decodeAuthored", "formulaCalculation", "exportDocument", "reconstructResults"]);
  expect(yielded.filter(value => value === "formulaMapping").length).toBeGreaterThan(2);
  expect(result.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
  expect(result.document.sheets["sheet-1"].cells).toHaveLength(2050);
  expect(result.document.results.cells["sheet-2"]).toHaveLength(2050);
  expect(result.document.results.cells["sheet-2"]).toContainEqual({row: 2049, col: 0, data: {value: {kind: "number", value: 7}}});
  expect(result.warnings).toEqual([]);
  for (const target of ["xlsxUnzip", "xlsxParse", "mapDecodedXlsxWorkbook", "formulaMapping", "mapAuthoredCells", "attributeFilterVisibility", "decodeAuthored", "formulaCalculation", "exportDocument", "reconstructResults"]) {
    const error = new Error("Cancelled");
    await expect(parseRuntimeXlsxWorkbook(bytes, options, evaluation, {onProgress(value) {phase = value;}, async yieldControl() {
      if (phase === target) throw error;
    }})).rejects.toBe(error);
  }
});
