import {ownData} from "@msheet/core/owned-data";
import {DEFAULT_SPREADSHEET_TABLE_STYLE_OPTIONS} from "@msheet/core/tables";
import type {WorkbookDocument} from "@msheet/workbook-runtime";
import {NativeWorkbookFormatError} from "./native-envelope";
import {mapLegacyNativeSheet} from "./legacy-native-sheet";
import {mapLegacyNativeObjects} from "./legacy-native-objects";

const settingsFields = ["locale", "functionLanguage", "dateOrderPreference", "decimalSeparator", "thousandsSeparator", "currencySymbol"] as const;
const fields = new Set<string>(["sheets", "sheetOrder", "config", "namedRanges", "tables", "pivotSources", "pivotTables", "sheetObjects", "customColors", ...settingsFields]);

/** Private, deliberately incomplete migration draft. Pivot owners/results and
 * formula evaluation inputs require dedicated mapping before runtime loading. */
export function mapLegacyNativeWorkbook(input: unknown, defaults: Pick<WorkbookDocument, "defaultGrid" | "settings">, maxCells: number) {
  const fail = (message: string): never => {throw new NativeWorkbookFormatError("invalid-document", message);};
  const data = ownData(input), fallback = ownData(defaults);
  if (!Number.isSafeInteger(maxCells) || maxCells < 1) return fail("Invalid workbook migration cell limit.");
  if (!data || typeof data !== "object" || Array.isArray(data)) return fail("Invalid legacy workbook.");
  const root = data as Record<string, unknown>;
  if (Object.keys(root).some(key => !fields.has(key))) return fail("Unknown legacy workbook field.");
  const record = (input: unknown): Record<string, unknown> => {
    if (!input || typeof input !== "object" || Array.isArray(input)) return fail("Invalid legacy workbook catalog.");
    return input as Record<string, unknown>;
  };
  const sourceSheets = record(root.sheets), ids = Object.keys(sourceSheets), order = root.sheetOrder;
  if (!ids.length || !Array.isArray(order) || order.length !== ids.length || new Set(order).size !== ids.length
    || order.some(id => typeof id !== "string" || !Object.hasOwn(sourceSheets, id))) return fail("Invalid legacy worksheet order.");
  const config = root.config === undefined ? {} : record(root.config);
  if (Object.keys(config).some(key => key !== "rows" && key !== "cols")) return fail("Unknown legacy grid setting.");
  const defaultGrid = {rows: config.rows === undefined ? fallback.defaultGrid.rows : config.rows, cols: config.cols === undefined ? fallback.defaultGrid.cols : config.cols};
  if (typeof defaultGrid.rows !== "number" || typeof defaultGrid.cols !== "number"
    || ![defaultGrid.rows, defaultGrid.cols].every(value => Number.isSafeInteger(value) && value > 0)) return fail("Invalid legacy default grid.");
  const grid = {rows: defaultGrid.rows, cols: defaultGrid.cols};
  const settings = {...fallback.settings};
  for (const field of settingsFields) if (root[field] !== undefined) {
    if (typeof root[field] !== "string") return fail("Invalid legacy workbook setting.");
    Object.assign(settings, {[field]: root[field]});
  }
  const sheets: Record<string, ReturnType<typeof mapLegacyNativeSheet>["sheet"]> = Object.create(null);
  const cachedCells: Record<string, ReturnType<typeof mapLegacyNativeSheet>["cached"]> = Object.create(null);
  const filteredRows: Record<string, unknown> = Object.create(null);
  const formulas: {sheetId: string; row: number; col: number; formula: string}[] = [];
  let count = 0;
  for (const id of order as string[]) {
    const mapped = mapLegacyNativeSheet(sourceSheets[id], grid, Math.max(1, maxCells - count));
    if (mapped.sheet.id !== id) return fail("Legacy worksheet identity disagrees with its catalog key.");
    count += mapped.cached.length;
    if (count > maxCells) return fail("Legacy workbook exceeds the migration cell limit.");
    sheets[id] = mapped.sheet; cachedCells[id] = mapped.cached; filteredRows[id] = mapped.filteredRows;
    for (const cell of mapped.sheet.cells) if (cell.data.content.kind === "formula") formulas.push({sheetId: id, row: cell.row, col: cell.col, formula: cell.data.content.formula});
  }
  const tables: Record<string, unknown> = Object.create(null);
  for (const [id, input] of Object.entries(root.tables === undefined ? {} : record(root.tables))) {
    const table = record(input);
    if (table.style === undefined) {tables[id] = table; continue;}
    const partial = record(table.style);
    for (const [key, value] of Object.entries(partial)) {
      if (!Object.hasOwn(DEFAULT_SPREADSHEET_TABLE_STYLE_OPTIONS, key) || typeof value !== "boolean")
        return fail("Invalid legacy table style flag.");
    }
    tables[id] = {...table, style: {...DEFAULT_SPREADSHEET_TABLE_STYLE_OPTIONS, ...partial}};
  }
  return ownData({document: {sheets, sheetOrder: order as string[], defaultGrid: grid, settings,
    namedRanges: root.namedRanges === undefined ? {} : record(root.namedRanges), tables,
    sheetObjects: mapLegacyNativeObjects(root.sheetObjects === undefined ? {} : record(root.sheetObjects)), customColors: root.customColors === undefined ? [] : root.customColors},
    cachedCells, filteredRows, formulas,
    legacyPivotSources: root.pivotSources === undefined ? {} : record(root.pivotSources),
    legacyPivotTables: root.pivotTables === undefined ? {} : record(root.pivotTables)});
}
