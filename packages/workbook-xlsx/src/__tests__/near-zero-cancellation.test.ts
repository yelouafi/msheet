import {expect, it} from "vitest";
import {writeXlsx} from "@msheet/xlsx";
import {parseRuntimeXlsxWorkbook} from "../runtime-xlsx-import";

it("agrees with a generated Excel zero cache for a cancelling root", async () => {
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false,
    styles: [{}], sheets: [{name: "Generated", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      rows: [], columns: [], merges: [], cells: [{row: 0, col: 0, formula: {kind: "ordinary", expression: "0.5-0.4-0.1"}, value: {kind: "number", value: 0}},
        {row: 1, col: 0, formula: {kind: "ordinary", expression: "0.5-0.4-0.1"}, value: {kind: "number", value: 1}}]}]});
  const imported = await parseRuntimeXlsxWorkbook(bytes);
  expect(imported.warnings).toEqual([{code: "formula-result", sheetName: "Generated",
    message: "1 formula(s) compute differently than the results saved in the file (for example A2). msheet shows its own results."}]);
  expect(imported.document.sheets["sheet-1"].cells).toHaveLength(2);
  expect(imported.document.results.cells["sheet-1"]).toHaveLength(2);
  expect(imported.document.results.cells["sheet-1"].map(cell => cell.data.value)).toEqual([{kind: "number", value: 0}, {kind: "number", value: 0}]);
});
