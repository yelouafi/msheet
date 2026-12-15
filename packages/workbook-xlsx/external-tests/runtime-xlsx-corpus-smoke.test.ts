import {readFileSync} from "node:fs";
import {expect, it} from "vitest";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {parseXlsxWorkbook} from "../src/index";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const evaluation = {time: 1000, timeZoneOffsetMinutes: 0, randomSeed: 42};
for (const [vendor, file] of [
  ["apache-poi", "WithVariousData.xlsx"],
  ["libreoffice", "TableStyleTest.xlsx"],
  ["apache-poi", "TwoSheetsOneHidden.xlsx"],
  ["libreoffice", "tdf165180_date1904.xlsx"],
  ["apache-poi", "WidthsAndHeights.xlsx"],
]) it(`imports ${vendor}/${file} through the runtime boundary`, async () => {
  const bytes = readFileSync(new URL(`../../xlsx/test-data/xlsx-corpus/${vendor}/${file}`, import.meta.url));
  const legacy = await parseXlsxWorkbook(bytes), imported = await parseRuntimeXlsxWorkbook(bytes, options, evaluation);
  expect(imported.warnings).toEqual([...legacy.warnings, ...(file === "TableStyleTest.xlsx" ? [{code: "unsupported-content", sheetName: "Sheet1", message: "2 legacy cell formula(s) use unverified implicit-intersection contexts (for example B10, C10); formulas were retained unchanged and may calculate differently."}] : [])]);
  expect(imported.document.sheetOrder).toEqual(legacy.document.sheetOrder);
  expect(imported.document.tables).toMatchObject(Object.fromEntries(Object.entries(legacy.document.tables ?? {}).map(([id, {filterLoss: _filterLoss, ...table}]) => [id, table])));
  for (const id of imported.document.sheetOrder) {
    const {cells, filters: _filters, filteredRows: _filtered, filterLoss: _filterLoss, ...metadata} = legacy.document.sheets[id];
    expect(imported.document.sheets[id]).toMatchObject(Object.fromEntries(Object.entries(metadata).filter(([, value]) => value !== undefined)));
    for (const [key, cell] of Object.entries(cells)) {
      const [row, col] = key.split(",").map(Number);
      const mapped = imported.document.sheets[id].cells.find(entry => entry.row === row && entry.col === col);
      if (cell.hyperlink) expect(mapped?.data.hyperlink).toEqual(cell.hyperlink);
      if (cell.note) expect(mapped?.data.note).toEqual(cell.note);
    }
  }
  expect(loadWorkbookRuntime(imported.document, options, () => {}).status).toBe("loaded");
  const saved = await serializeRuntimeXlsxWorkbook(imported.document, options);
  const restored = await parseRuntimeXlsxWorkbook(saved.bytes, options, evaluation);
  expect(restored.document.sheetOrder).toHaveLength(imported.document.sheetOrder.length);
  expect(Object.values(restored.document.tables).map(table => table.name)).toEqual(Object.values(imported.document.tables).map(table => table.name));
  for (const id of restored.document.sheetOrder) {
    expect(restored.document.sheets[id].name).toBe(imported.document.sheets[id].name);
    expect(restored.document.sheets[id].visibility).toBe(imported.document.sheets[id].visibility);
    for (const entry of imported.document.sheets[id].cells) {
      if (entry.data.note || entry.data.hyperlink) {
        const cell = restored.document.sheets[id].cells.find(cell => cell.row === entry.row && cell.col === entry.col);
        if (entry.data.note) expect(cell?.data.note).toEqual(entry.data.note);
        if (entry.data.hyperlink) expect(cell?.data.hyperlink).toEqual(entry.data.hyperlink);
      }
    }
  }
});
