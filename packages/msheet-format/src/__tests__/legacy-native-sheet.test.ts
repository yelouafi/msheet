import {expect, it} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readMsheet, writeMsheet} from "../msheet-adapter";
import {mapLegacyNativeSheet} from "../legacy-native-sheet";

it("maps real legacy worksheet cells and metadata into a loadable replacement document", () => {
  const engine = new SpreadsheetEngine({rows: 20, cols: 10, persistence: null}), id = engine.getState().sheetOrder[0];
  engine.setCellInput(id, 3, 2, "42"); engine.setCellInput(id, 0, 0, "Résumé");
  const legacy = readMsheet(writeMsheet(engine.createWorkbookDocument())).sheets[id];
  const mapped = mapLegacyNativeSheet({...legacy, hiddenRows: {2: true}, frozenRows: 1, tabColor: "#ff0000"}, {rows: 20, cols: 10}, 100);
  const base = createWorkbookRuntime({rows: 20, cols: 10}, () => {}).snapshot().document();
  const loaded = loadWorkbookRuntime({...base, sheets: {[id]: mapped.sheet}, sheetOrder: [id], results: {...base.results,
    cells: {[id]: mapped.cached}, formulaEvaluations: {[id]: []}, filteredRows: {[id]: mapped.filteredRows}}}, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().cell(id, {row: 3, col: 2})?.input).toBe("42");
  expect(loaded.runtime.snapshot().sheet(id)).toMatchObject({hiddenRows: {2: true}, frozenRows: 1, tabColor: "#ff0000"});
  expect(mapped.sheet.cells.map(cell => [cell.row, cell.col])).toEqual([[0, 0], [3, 2]]);
});
it("separates filter visibility and preserves the legacy range filter under an explicit identity", () => {
  const sheet = {id: "sheet-1", name: "Sheet1", cells: {"0,0": {input: "Name", value: "Name"}, "1,0": {input: "B", value: "B"}, "2,0": {input: "A", value: "A"}}, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {},
    filters: {range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, criteria: {0: {type: "equals", value: "A"}}}, filteredRows: {1: true}, hiddenRows: {2: true}};
  const mapped = mapLegacyNativeSheet(sheet, {rows: 10, cols: 5}, 10);
  expect(mapped.sheet.filters).toEqual({default: {...sheet.filters, hasHeaders: true, hasTotals: false}});
  expect(mapped.filteredRows).toEqual({1: true}); expect(mapped.sheet).not.toHaveProperty("filteredRows");
  expect(mapped.sheet.hiddenRows).toEqual({2: true});
  const base = createWorkbookRuntime({rows: 10, cols: 5}, () => {}).snapshot().document();
  const loaded = loadWorkbookRuntime({...base, sheets: {"sheet-1": mapped.sheet}, results: {...base.results,
    cells: {"sheet-1": mapped.cached}, formulaEvaluations: {"sheet-1": []}, filteredRows: {"sheet-1": mapped.filteredRows}}}, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({1: true});
  sheet.filters.criteria[0].value = "B"; expect(mapped.sheet.filters?.default.criteria[0]).toMatchObject({value: "A"});
});
it("rejects noncanonical/out-of-grid coordinates, unknown owners, and cell-limit overflow", () => {
  const cell = {input: "x", value: "x"}, base = {id: "sheet-1", name: "Sheet1", cells: {}};
  for (const key of ["01,0", "-1,0", "0,2", "2,0", "0,0junk", "9007199254740992,0"])
    expect(() => mapLegacyNativeSheet({...base, cells: {[key]: cell}}, {rows: 2, cols: 2}, 10)).toThrow();
  expect(() => mapLegacyNativeSheet({...base, filters: {hasHeaders: false}}, {rows: 2, cols: 2}, 10)).toThrow("Unknown legacy filter");
  expect(() => mapLegacyNativeSheet({...base, unknownOwner: {}}, {rows: 2, cols: 2}, 10)).toThrow("Unknown");
  expect(() => mapLegacyNativeSheet({...base, cells: {"0,0": cell, "1,0": cell}}, {rows: 2, cols: 2}, 1)).toThrow("cell limit");
});
