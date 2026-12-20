import { isGridSize, MAX_SHEET_COUNT } from "@msheet/core/cell-address";
import { WORKSHEET_ZOOM_MIN, WORKSHEET_ZOOM_MAX, WORKSHEET_ZOOM_DEFAULT, MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { documentSheetFields } from "../model/document-sheet-fields";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData } from "../internal/owned-data";
import { readDocumentRecord } from "../model/document-record";
import { isValidWorksheetName } from "../model/sheet-name";
import type { CalculationBudget } from "../model/calculation-limits";

export interface DocumentSheetHeader {
  id: string; name: string; gridRows: number; gridCols: number;
  defaultRowHeight?: number; zoom?: number;
  visibility?: "visible" | "hidden"; showGridlines?: boolean; showZeros?: boolean;
  frozenRows?: number; frozenColumns?: number; tabColor?: string;
}

/** Validate catalog identity and presentation before resolving any cross-sheet
 * owners. Other declared worksheet fields are left to their explicit decoders. */
export function decodeDocumentSheetHeaders(sheetsInput: unknown, orderInput: unknown, workbookName: string | null, budget: CalculationBudget) {
  if (!sheetsInput || typeof sheetsInput !== "object" || Array.isArray(sheetsInput)
    || ![null, Object.prototype].includes(Object.getPrototypeOf(sheetsInput)) || !Array.isArray(orderInput)) throw new TypeError("Invalid document sheet catalog.");
  const fields = Object.getOwnPropertyDescriptors(sheetsInput), keys = Reflect.ownKeys(fields);
  if (!keys.length || keys.length > MAX_SHEET_COUNT || orderInput.length !== keys.length) throw new TypeError("Document sheet order must include every sheet.");
  budget.charge("maxMaterializedCells", keys.length * 2);
  const sheets: Record<string, DocumentSheetHeader> = Object.create(null), names = new Set<string>();
  let visible = false;
  for (const key of keys) {
    if (typeof key !== "string" || !key.length || !("value" in fields[key])) throw new TypeError("Invalid document sheet identity.");
    const sheet = readDocumentRecord(fields[key].value, documentSheetFields);
    if (sheet.id !== key || !isValidWorksheetName(sheet.name)) throw new TypeError("Invalid document sheet identity or name.");
    const name = sheet.name.toUpperCase();
    if (names.has(name) || workbookName !== null && sheet.name.trim().toUpperCase() === workbookName.trim().toUpperCase()) throw new TypeError("Document qualifier names conflict.");
    names.add(name);
    if (typeof sheet.gridRows !== "number" || typeof sheet.gridCols !== "number" || !isGridSize(sheet.gridRows, sheet.gridCols)) throw new TypeError("Invalid document worksheet grid.");
    const rows = sheet.gridRows as number, cols = sheet.gridCols as number;
    const defaultRowHeight = sheet.defaultRowHeight;
    if (defaultRowHeight !== undefined && (typeof defaultRowHeight !== "number" || !Number.isSafeInteger(defaultRowHeight)
      || defaultRowHeight < MIN_ROW_HEIGHT)) throw new TypeError("Invalid document default row height.");
    const visibility = sheet.visibility === undefined ? "visible" : sheet.visibility, showGridlines = sheet.showGridlines === undefined ? true : sheet.showGridlines;
    if (visibility !== "visible" && visibility !== "hidden" || typeof showGridlines !== "boolean") throw new TypeError("Invalid document sheet visibility.");
    const showZeros = sheet.showZeros === undefined ? true : sheet.showZeros;
    if (typeof showZeros !== "boolean") throw new TypeError("Invalid document sheet showZeros.");
    const zoom = sheet.zoom;
    if (zoom !== undefined && (typeof zoom !== "number" || !Number.isInteger(zoom)
      || zoom < WORKSHEET_ZOOM_MIN || zoom > WORKSHEET_ZOOM_MAX)) throw new TypeError("Invalid document sheet zoom.");
    const frozenRows = sheet.frozenRows === undefined ? 0 : sheet.frozenRows, frozenColumns = sheet.frozenColumns === undefined ? 0 : sheet.frozenColumns;
    if (typeof frozenRows !== "number" || !Number.isSafeInteger(frozenRows) || frozenRows < 0 || frozenRows >= rows
      || typeof frozenColumns !== "number" || !Number.isSafeInteger(frozenColumns) || frozenColumns < 0 || frozenColumns >= cols) throw new TypeError("Invalid document frozen panes.");
    const tabColor = sheet.tabColor === undefined ? undefined : typeof sheet.tabColor === "string" ? normalizeDocumentColor(sheet.tabColor) : null;
    if (sheet.tabColor !== undefined && !tabColor) throw new TypeError("Invalid document tab color.");
    sheets[key] = {id: key, name: sheet.name, gridRows: rows, gridCols: cols,
      ...(defaultRowHeight === undefined ? {} : {defaultRowHeight}),
      ...(sheet.visibility === undefined ? {} : {visibility}),
      ...(sheet.showGridlines === undefined ? {} : {showGridlines}),
      ...(sheet.showZeros === undefined ? {} : {showZeros}),
      ...(zoom === undefined || zoom === WORKSHEET_ZOOM_DEFAULT ? {} : {zoom}),
      ...(sheet.frozenRows === undefined ? {} : {frozenRows}),
      ...(sheet.frozenColumns === undefined ? {} : {frozenColumns}),
      ...(typeof tabColor === "string" ? {tabColor} : {})};
    visible ||= visibility === "visible";
  }
  if (!visible) throw new TypeError("Document requires a visible worksheet.");
  const order: string[] = [], seen = new Set<string>();
  for (let index = 0; index < orderInput.length; index++) {
    const entry = Object.getOwnPropertyDescriptor(orderInput, String(index));
    if (!entry || !("value" in entry) || typeof entry.value !== "string" || !Object.hasOwn(sheets, entry.value) || seen.has(entry.value)) throw new TypeError("Invalid document sheet order.");
    seen.add(entry.value); order.push(entry.value);
  }
  return ownData({sheets, sheetOrder: order});
}
