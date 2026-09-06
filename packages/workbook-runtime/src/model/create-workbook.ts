import { ownData, type Immutable } from "../internal/owned-data";
import type { WorkbookSettings, WorkbookState } from "./workbook";
import { prepareSettings } from "../features/settings";
import { DEFAULT_ROWS, DEFAULT_COLS } from "@msheet/core/spreadsheet-defaults";

export function createEmptyWorkbook(options: {
  rows?: number;
  cols?: number;
  settings?: Partial<WorkbookSettings>;
} = {}): Immutable<WorkbookState> {
  const input = ownData(options);
  const rows = input.rows ?? DEFAULT_ROWS;
  const cols = input.cols ?? DEFAULT_COLS;
  if (!Number.isSafeInteger(rows) || rows < 1 || !Number.isSafeInteger(cols) || cols < 1) {
    throw new RangeError("Grid dimensions must be positive safe integers.");
  }
  const settings = prepareSettings({
    locale: "en-US", functionLanguage: "", dateOrderPreference: "browser",
    decimalSeparator: "", thousandsSeparator: "", currencySymbol: "", workbookName: null,
  }, input.settings ?? {});
  if (settings.workbookName?.toUpperCase() === "SHEET1") throw new TypeError("Workbook name conflicts with the initial worksheet name.");
  return ownData({
    evaluation: {time: 0, randomSeed: 0},
    document: {
      sheets: {
        "sheet-1": {
          id: "sheet-1", name: "Sheet1", gridRows: rows, gridCols: cols,
          cells: null, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {},
          visibility: "visible", showGridlines: true,
        },
      },
      sheetOrder: ["sheet-1"], namedRanges: {}, tables: {}, pivotSources: {}, pivotTables: {}, sheetObjects: {},
      defaultGrid: { rows, cols }, settings, customColors: [],
    },
    calculation: { formulaEvaluations: {}, tableDefinitions: {}, cells: { "sheet-1": null }, programs: { "sheet-1": null }, dependencies: { "sheet-1": null }, readIndex: {}, volatileFormulas: { "sheet-1": null }, spillAnchors: { "sheet-1": null }, filteredRows: { "sheet-1": {} }, pivots: {}, generated: {} },
    identities: { nextSheet: 2, nextTable: 1, nextTableColumn: 1, nextPivotField: 1, nextRule: 1, nextObject: 1, nextPivot: 1, nextBorderOrder: 1 },
  });
}
