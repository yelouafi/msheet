import type { AuthoredName as NamedRange } from "../model/workbook";
import { decodeDocumentNameBindings } from "./document-name-bindings";
import { getNamedRangeStorageKey, isValidNamedRangeName } from "@msheet/core/named-ranges";
import type { NamedRangeScope } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";

/** Preserve scope, error tombstones and relative formula bases. Sheet identities
 * are already decoded; table-name collisions and Pivot source ownership remain
 * whole-document checks after those catalogs have been decoded. */
export function decodeDocumentNames(input: unknown, sheets: Readonly<Record<string, {readonly name: string; readonly gridRows: number; readonly gridCols: number}>>, budget: CalculationBudget) {
  if (!input || typeof input !== "object" || Array.isArray(input)
    || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid document name catalog.");
  const fields = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(fields);
  budget.charge("maxMaterializedCells", keys.length);
  const names: Record<string, Immutable<NamedRange>> = Object.create(null);
  for (const key of keys) {
    if (typeof key !== "string" || !("value" in fields[key])) throw new TypeError("Invalid document name entry.");
    const value = record(fields[key].value, ["name", "sheetId", "start", "end", "scope", "source", "referenceError", "refersTo", "baseCell", "comment", "formulaBindings"]);
    if (typeof value.name !== "string" || !isValidNamedRangeName(value.name) || typeof value.sheetId !== "string" || !value.sheetId.length) throw new TypeError("Invalid document defined name.");
    let scope: NamedRangeScope | undefined;
    if (value.scope !== undefined) {
      const input = record(value.scope, ["kind", "sheetId"]);
      if (input.kind === "workbook") { record(input, ["kind"]); scope = {kind: "workbook"}; }
      else if (input.kind === "worksheet" && typeof input.sheetId === "string" && Object.hasOwn(sheets, input.sheetId)) scope = {kind: "worksheet", sheetId: input.sheetId};
      else throw new TypeError("Invalid defined-name worksheet scope.");
    }
    if (getNamedRangeStorageKey(value.name, scope) !== key) throw new TypeError("Noncanonical defined-name storage key.");
    if (value.referenceError !== undefined && value.referenceError !== "#REF!") throw new TypeError("Invalid defined-name reference error.");
    const sheet = Object.hasOwn(sheets, value.sheetId) ? sheets[value.sheetId] : undefined;
    if (!sheet && value.referenceError !== "#REF!") throw new TypeError("Missing defined-name target worksheet.");
    const coord = (input: unknown, inGrid: boolean) => {
      const value = record(input, ["row", "col"]);
      if (typeof value.row !== "number" || !Number.isSafeInteger(value.row) || value.row < 0 || value.row >= Number.MAX_SAFE_INTEGER
        || typeof value.col !== "number" || !Number.isSafeInteger(value.col) || value.col < 0 || value.col >= Number.MAX_SAFE_INTEGER
        || inGrid && sheet && (value.row >= sheet.gridRows || value.col >= sheet.gridCols)) throw new TypeError("Invalid defined-name coordinate.");
      return {row: value.row, col: value.col};
    };
    if (value.refersTo !== undefined && (typeof value.refersTo !== "string" || !value.refersTo.startsWith("=") || value.refersTo.length <= 1)) throw new TypeError("Invalid defined-name formula.");
    if (value.comment !== undefined && (typeof value.comment !== "string" || value.comment.length > 255)) throw new TypeError("Invalid defined-name comment.");
    let source: NamedRange["source"];
    if (value.source !== undefined) {
      const input = record(value.source, ["kind", "pivotTableId"]);
      if (input.kind !== "pivotTableResult" || typeof input.pivotTableId !== "string" || !input.pivotTableId.trim()
        || value.refersTo !== undefined || value.referenceError !== undefined) throw new TypeError("Invalid defined-name Pivot source.");
      source = {kind: "pivotTableResult", pivotTableId: input.pivotTableId};
    }
    const inGrid = value.referenceError === undefined && value.refersTo === undefined;
    names[key] = ownData({name: value.name, sheetId: value.sheetId, start: coord(value.start, inGrid), end: coord(value.end, inGrid),
      ...(scope === undefined ? {} : {scope}), ...(source === undefined ? {} : {source}),
      ...(value.referenceError === undefined ? {} : {referenceError: value.referenceError}),
      ...(typeof value.refersTo === "string" ? {refersTo: value.refersTo} : {}),
      ...(value.baseCell === undefined ? {} : {baseCell: coord(value.baseCell, true)}),
      ...(typeof value.comment === "string" ? {comment: value.comment} : {}),
    });
    if (value.formulaBindings !== undefined) names[key] = ownData({...names[key],
      formulaBindings: decodeDocumentNameBindings(value.formulaBindings, names[key], sheets, budget)});
  }
  return ownData(names);
}
