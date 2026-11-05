import {afterEach, expect, it, vi} from "vitest";
import {writeXlsx} from "@msheet/xlsx";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {CALCULATION_SEMANTICS_VERSION} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook} from "../runtime";

afterEach(() => {vi.restoreAllMocks(); vi.unstubAllEnvs();});
async function generatedWorkbook() {
  return writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [{name: "Clock", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], merges: [], cells: ['DATEVALUE("1-Feb")', "TODAY()", "NOW()"].map((expression, row) => ({row, col: 0,
        formula: {kind: "ordinary" as const, expression}, value: {kind: "number" as const, value: 0}}))}]});
}
it("captures the XLSX default clock before I/O even if the host zone changes during import", async () => {
  const bytes = await generatedWorkbook();
  vi.stubEnv("TZ", "America/Los_Angeles");
  vi.spyOn(Date, "now").mockReturnValue(1798763400000);
  vi.spyOn(Math, "random").mockReturnValue(0.25);
  expect(new Date(1798763400000).getTimezoneOffset()).toBe(480);
  const imported = await parseRuntimeXlsxWorkbook(bytes, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, undefined,
    {async yieldControl() {vi.stubEnv("TZ", "Europe/Paris");}});
  expect(new Date(1798763400000).getTimezoneOffset()).toBe(-60);
  expect(imported.document.results.evaluation).toEqual({time: 1798763400000, timeZoneOffsetMinutes: -480,
    randomSeed: 1073741824, calculationSemantics: CALCULATION_SEMANTICS_VERSION});
  expect(imported.document.results.formulaEvaluations["sheet-1"].map(cell => cell.data.timeZoneOffsetMinutes)).toEqual([-480, -480, -480]);
  expect(imported.document.results.cells["sheet-1"].map(cell => cell.data.value)).toEqual([
    {kind: "number", value: 46054}, {kind: "number", value: 46387}, {kind: "number", value: 46387.6875},
  ]);
});
it("requires the offset on an explicit XLSX evaluation input", async () => {
  const bytes = await generatedWorkbook();
  // @ts-expect-error Explicit clocks may not silently fill an offset from the host.
  const imported = parseRuntimeXlsxWorkbook(bytes, {}, {time: 1798763400000, randomSeed: 42});
  await expect(imported).rejects.toMatchObject({code: "invalid-file", message: "Invalid document evaluation inputs."});
});
