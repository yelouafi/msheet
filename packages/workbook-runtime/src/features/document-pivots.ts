import {pivotNameKey} from "@msheet/core";
import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredPivot } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentPivotDefinition } from "./document-pivot-definition";

/** Decode authored Pivot owners without deriving placements from partial results.
 * Extents, field semantics and source/result coherence are reconstruction checks. */
export function decodeDocumentPivots(input: unknown,
  sheets: Readonly<Record<string, {readonly gridRows: number; readonly gridCols: number}>>,
  sources: Readonly<Record<string, {readonly id: string}>>, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend) {
  if (!input || typeof input !== "object" || Array.isArray(input) || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid Pivot catalog.");
  const fields = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(fields);
  budget.charge("maxMaterializedCells", keys.length);
  const names = new Map<string, Set<string>>(), pivots: Record<string, Immutable<AuthoredPivot>> = Object.create(null);
  for (const key of keys) {
    if (typeof key !== "string" || !key.trim() || !("value" in fields[key])) throw new TypeError("Invalid Pivot catalog entry.");
    const value = record(fields[key].value, ["id", "name", "sourceId", "sheetId", "anchor", "definition"]);
    if (value.id !== key || typeof value.name !== "string" || !value.name.trim() || (typeof value.sheetId === "string" && names.get(value.sheetId)?.has(pivotNameKey(value.name)))
      || typeof value.sourceId !== "string" || !Object.hasOwn(sources, value.sourceId)
      || typeof value.sheetId !== "string" || !Object.hasOwn(sheets, value.sheetId)) throw new TypeError("Invalid Pivot identity, source or destination.");
    const sheetNames = names.get(value.sheetId) ?? new Set<string>();
    sheetNames.add(pivotNameKey(value.name));
    names.set(value.sheetId, sheetNames);
    const grid = sheets[value.sheetId], anchor = record(value.anchor, ["row", "col"]);
    if (typeof anchor.row !== "number" || !Number.isSafeInteger(anchor.row) || anchor.row < 0 || anchor.row >= grid.gridRows
      || typeof anchor.col !== "number" || !Number.isSafeInteger(anchor.col) || anchor.col < 0 || anchor.col >= grid.gridCols) throw new TypeError("Invalid Pivot destination anchor.");
    pivots[key] = ownData({id: key, name: value.name, sourceId: value.sourceId, sheetId: value.sheetId,
      anchor: {row: anchor.row, col: anchor.col}, definition: decodeDocumentPivotDefinition(value.definition, budget, numericBackend)});
  }
  return ownData(pivots);
}
