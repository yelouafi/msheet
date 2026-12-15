import {expect, it} from "vitest";
import {encodeXlsxCoreWorkbook, readXlsx, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {writeOoxmlArchive} from "@msheet/ooxml";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each(["1900", "1904"] as const)("normalizes dates but preserves time fractions from the %s system", async dateSystem => {
  const dateSerial = dateSystem === "1904" ? 0 : 1462;
  const workbook: XlsxCoreWorkbookRecord = {
    dateSystem, calculationMode: "automatic", fullCalculationOnLoad: true,
    styles: [{}, {numberFormat: "yyyy-mm-dd"}, {numberFormat: "yyyy-mm-dd hh:mm"},
      {numberFormat: "hh:mm"}, {numberFormat: "[h]:mm"}],
    sheets: [{name: "Dates", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], merges: [], cells: [
        {row: 0, col: 0, styleIndex: 1, value: {kind: "number", value: dateSerial}},
        {row: 1, col: 0, styleIndex: 2, value: {kind: "number", value: dateSerial + 0.5}},
        {row: 2, col: 0, styleIndex: 3, value: {kind: "number", value: 0.5}},
        {row: 3, col: 0, styleIndex: 4, value: {kind: "number", value: 1.5}},
        {row: 4, col: 0, value: {kind: "number", value: 0.5}},
        {row: 2, col: 1, formula: {kind: "ordinary", expression: "A3*24"}, value: {kind: "number", value: 12}},
        {row: 0, col: 1, styleIndex: 1, formula: {kind: "ordinary", expression: "DATE(1904,1,1)"}, value: {kind: "number", value: dateSerial}},
      ]}],
  };
  const bytes = await writeOoxmlArchive(encodeXlsxCoreWorkbook(workbook)), original = bytes.slice();
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, adapter = new RuntimeWorkbookXlsxAdapter(options);
  const imported = await adapter.import(bytes);
  expect(imported.diagnostics).toEqual([{severity: "warning", code: "unsupported-content", sheetName: "Dates", message: "1 legacy cell formula(s) use unverified implicit-intersection contexts (for example B1); formulas were retained unchanged and may calculate differently."}]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot(), sheetId = snapshot.sheets[0].id;
    const expected = [[0, 0, 1462], [1, 0, 1462.5], [2, 0, 0.5], [3, 0, 1.5], [4, 0, 0.5], [2, 1, 12], [0, 1, 1462]];
    for (const [row, col, value] of expected) expect(snapshot.cell(sheetId, {row, col})?.value, `${row},${col}`)
      .toEqual({kind: "number", value});
    expect(snapshot.cells(sheetId, {start: {row: 0, col: 0}, end: {row: 4, col: 1}})).toHaveLength(7);
    expect(snapshot.cell(sheetId, {row: 3, col: 0})).toMatchObject({input: "1900-01-01T12:00:00.000Z", value: {kind: "number", value: 1.5},
      source: {kind: "temporal", temporalKind: "time"}, format: {displayFormat: "[h]:mm"}});
    expect(snapshot.cell(sheetId, {row: 2, col: 0})?.source).toEqual({kind: "temporal", temporalKind: "time"});
    const exported = await adapter.export(snapshot.document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.dateSystem).toBe("1900");
    for (const [row, col, value] of expected) expect(decoded.workbook.sheets[0].cells.find(cell => cell.row === row && cell.col === col)?.value)
      .toEqual({kind: "number", value});
    const again = await adapter.import(exported.bytes);
    const reloaded = loadWorkbookRuntime(again.document, options, () => {});
    if (reloaded.status !== "loaded") throw Error(reloaded.message);
    try {
      for (const [row, col, value] of expected) expect(reloaded.runtime.snapshot().cell("sheet-1", {row, col})?.value)
        .toEqual({kind: "number", value});
    } finally {reloaded.runtime.dispose();}
    expect(loaded.runtime.snapshot()).toBe(snapshot);
    expect(bytes).toEqual(original);
  } finally {loaded.runtime.dispose();}
});
