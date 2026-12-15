import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook} from "@msheet/xlsx";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook} from "../runtime";

it("distinguishes imported empty inlineStr from blank in logical conditions and recalculates after editing", async () => {
  const base = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic",
    fullCalculationOnLoad: true, styles: [{}], sheets: [{name: "Sheet1", visibility: "visible",
      showGridlines: true, frozenRows: 0, frozenColumns: 0, rows: [], columns: [], merges: [], cells: []}]});
  const worksheet = new TextEncoder().encode(
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">'
    + '<c r="A1" t="inlineStr"><is><t></t></is></c>'
    + '<c r="B1"><f>IF(A1,1,0)</f></c><c r="C1"><f>IF(A2,1,0)</f></c>'
    + '</row></sheetData></worksheet>');
  const bytes = await writeOoxmlArchive(createOoxmlPackage([
    ...[...base.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
    ["xl/worksheets/sheet1.xml", worksheet],
  ]));
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const imported = await parseRuntimeXlsxWorkbook(bytes, options, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  expect(imported.warnings).toEqual([]);
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(3);
  const loaded = loadWorkbookRuntime(imported.document, options, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    expect([0, 1, 2].map(col => runtime.snapshot().cell("sheet-1", {row: 0, col})?.value))
      .toEqual(["", {kind: "error", type: "#VALUE!"}, {kind: "number", value: 0}]);
    expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 0})).toBeUndefined();
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1",
      writes: [{row: 0, col: 0, input: "TRUE"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1});
  } finally {runtime.dispose();}
});
