import { createPivotRegionSource } from "@msheet/pivot";
import type { PivotSource } from "../model/workbook";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";

/** Metadata-only decoding. Loading a manual source must never recapture current
 * cells in place of its retained result's historical source snapshot. */
export function decodeDocumentPivotSources(input: unknown,
  sheets: Readonly<Record<string, {readonly gridRows: number; readonly gridCols: number}>>,
  tables: Readonly<Record<string, {readonly id: string}>>, budget: CalculationBudget) {
  if (!input || typeof input !== "object" || Array.isArray(input) || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid Pivot source catalog.");
  const descriptors = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(descriptors);
  budget.charge("maxMaterializedCells", keys.length);
  const sources: Record<string, Immutable<PivotSource>> = Object.create(null);
  const list = (input: unknown) => {
    if (!Array.isArray(input)) throw new TypeError("Expected Pivot source field list.");
    budget.charge("maxMaterializedCells", input.length);
    const result: unknown[] = [];
    for (let index = 0; index < input.length; index++) {
      const field = Object.getOwnPropertyDescriptor(input, String(index));
      if (!field || !("value" in field)) throw new TypeError("Invalid Pivot field list entry.");
      result.push(field.value);
    }
    return result;
  };
  for (const key of keys) {
    if (typeof key !== "string" || !key.trim() || !("value" in descriptors[key])) throw new TypeError("Invalid Pivot source identity.");
    const value = record(descriptors[key].value, ["id", "kind", "revision", "refreshPolicy", "tableId", "sheetId", "range", "fieldIds", "fields", "headerRow", "dataRange"]);
    if (value.id !== key || typeof value.revision !== "number" || !Number.isSafeInteger(value.revision) || value.revision < 1
      || value.refreshPolicy !== "manual" && value.refreshPolicy !== "onSourceChange") throw new TypeError("Invalid Pivot source revision or refresh policy.");
    const common = {id: key, revision: value.revision, refreshPolicy: value.refreshPolicy} as const;
    if (value.kind === "table") {
      record(value, ["id", "kind", "revision", "refreshPolicy", "tableId"]);
      if (typeof value.tableId !== "string" || !Object.hasOwn(tables, value.tableId)) throw new TypeError("Missing Pivot source table.");
      sources[key] = ownData({...common, kind: "table", tableId: value.tableId});
      continue;
    }
    if (typeof value.sheetId !== "string" || !Object.hasOwn(sheets, value.sheetId)) throw new TypeError("Missing Pivot source worksheet.");
    const sheet = sheets[value.sheetId], grid = {rows: sheet.gridRows, cols: sheet.gridCols};
    const coord = (input: unknown) => {
      const value = record(input, ["row", "col"]);
      if (typeof value.row !== "number" || !Number.isSafeInteger(value.row) || value.row < 0 || value.row >= grid.rows
        || typeof value.col !== "number" || !Number.isSafeInteger(value.col) || value.col < 0 || value.col >= grid.cols) throw new TypeError("Invalid Pivot source coordinate.");
      return {row: value.row, col: value.col};
    };
    const range = (input: unknown) => {
      const value = record(input, ["start", "end"]), start = coord(value.start), end = coord(value.end);
      if (start.row > end.row || start.col > end.col) throw new TypeError("Unordered Pivot source range.");
      return {start, end};
    };
    if (value.kind === "range") {
      record(value, ["id", "kind", "revision", "refreshPolicy", "sheetId", "range", "fieldIds"]);
      const bounds = range(value.range), ids = new Set<string>();
      const fieldIds = list(value.fieldIds).map(input => {
        if (typeof input !== "string" || !input.trim() || ids.has(input)) throw new TypeError("Invalid Pivot source field identity.");
        ids.add(input); return input;
      });
      if (fieldIds.length !== bounds.end.col - bounds.start.col + 1) throw new TypeError("Pivot source field count does not match its width.");
      sources[key] = ownData({...common, kind: "range", sheetId: value.sheetId, range: bounds, fieldIds});
    } else if (value.kind === "region") {
      record(value, ["id", "kind", "revision", "refreshPolicy", "sheetId", "fields", "headerRow", "dataRange"]);
      const fields = list(value.fields).map(input => {
        const value = record(input, ["id", "name", "sourceColumn"]);
        if (typeof value.id !== "string" || typeof value.name !== "string" || typeof value.sourceColumn !== "number") throw new TypeError("Invalid Pivot region field.");
        return {id: value.id, name: value.name, sourceColumn: value.sourceColumn};
      });
      if (value.headerRow !== null && typeof value.headerRow !== "number") throw new TypeError("Invalid Pivot region header.");
      const geometry = {id: key, sheetId: value.sheetId, fields, headerRow: value.headerRow, dataRange: value.dataRange === null ? null : range(value.dataRange), refreshPolicy: value.refreshPolicy} as const;
      // Shared geometry validation sees only descriptor-captured data, no readers.
      createPivotRegionSource(geometry, grid);
      sources[key] = ownData({...geometry, kind: "region", revision: value.revision});
    } else throw new TypeError("Invalid Pivot source kind.");
  }
  return ownData(sources);
}
