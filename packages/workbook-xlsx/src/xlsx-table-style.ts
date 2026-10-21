import {TABLE_HEADER_FILL, TABLE_HEADER_TEXT, TABLE_BANDED_ROW_FILL, TABLE_BANDED_COLUMN_FILL,
  TABLE_EMPHASIZED_COLUMN_FILL, TABLE_TOTAL_ROW_FILL, TABLE_TOTAL_ROW_SEPARATOR} from "@msheet/core/table-cell-style";
import {normalizeDocumentColor} from "@msheet/core/document-colors";
import type {XlsxCoreConcreteStyleRecord, XlsxCoreCustomTableStyleRecord, XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import type {CoreDifferentialStyleRegistry} from "./xlsx-codec-cells-styles";

const NAME = "MsheetFixedTable";
/** Concrete recipes live in the workbook adapter, never in standalone OOXML. */
function recipe(): {type: string; style: XlsxCoreConcreteStyleRecord; size?: number}[] {
  const header = {fillColor: TABLE_HEADER_FILL, font: {bold: true, color: normalizeDocumentColor(TABLE_HEADER_TEXT)!}};
  return [
    {type: "firstColumnStripe", size: 1, style: {fillColor: TABLE_BANDED_COLUMN_FILL}},
    {type: "secondColumnStripe", size: 1, style: {}},
    {type: "firstRowStripe", size: 1, style: {fillColor: TABLE_BANDED_ROW_FILL}},
    {type: "secondRowStripe", size: 1, style: {}},
    {type: "firstColumn", style: {fillColor: TABLE_EMPHASIZED_COLUMN_FILL, font: {bold: true}}},
    {type: "lastColumn", style: {fillColor: TABLE_EMPHASIZED_COLUMN_FILL, font: {bold: true}}},
    {type: "headerRow", style: header},
    {type: "firstHeaderCell", style: header},
    {type: "lastHeaderCell", style: header},
    {type: "totalRow", style: {fillColor: TABLE_TOTAL_ROW_FILL, border: {top: {style: "thin", color: TABLE_TOTAL_ROW_SEPARATOR}}}},
    {type: "firstTotalCell", style: {fillColor: TABLE_TOTAL_ROW_FILL, font: {bold: true}}},
    {type: "lastTotalCell", style: {fillColor: TABLE_TOTAL_ROW_FILL}},
  ];
}
export function fixedTableStyle(registry: CoreDifferentialStyleRegistry): XlsxCoreCustomTableStyleRecord {
  return {name: NAME, pivot: false, table: true, elements: recipe().map(({type, style, size}) => ({type, differentialStyleIndex: registry.addRequired(style), ...(size ? {size} : {})}))};
}
export const fixedTableStyleName = NAME;
export function stable(value: unknown): string {
  if (!value || typeof value !== "object") return JSON.stringify(value);
  if (Array.isArray(value)) return `[${value.map(stable).join(",")}]`;
  return `{${Object.entries(value).sort(([a], [b]) => a.localeCompare(b)).map(([key, item]) => `${key}:${stable(item)}`).join(",")}}`;
}
/** Recognize actual definitions, not just a producer-specific name. */
export function isFixedTableStyle(source: XlsxCoreWorkbookRecord, name: string): boolean {
  const definition = source.customTableStyles?.find(style => style.name === name), expected = recipe();
  if (!definition || !definition.table || definition.pivot) return false;
  const elements = new Map(definition.elements.map(element => [element.type, element]));
  if (elements.size !== definition.elements.length || definition.elements.some(element => !expected.some(item => item.type === element.type))) return false;
  return expected.every(item => {
    const actual = elements.get(item.type);
    // Excel omits empty second stripes and the OOXML default stripe size of 1.
    if (!actual) return item.type === "secondColumnStripe" || item.type === "secondRowStripe";
    const size = item.size === undefined ? actual.size : actual.size ?? 1;
    const style = actual.differentialStyleIndex === undefined ? {} : source.differentialStyles?.[actual.differentialStyleIndex];
    return size === item.size && stable(style) === stable(item.style);
  });
}
