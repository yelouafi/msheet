import type { SheetObject } from "../model/chart";

import { ownData, type Immutable } from "../internal/owned-data";
import { readDocumentRecord } from "../model/document-record";
import type { CalculationBudget } from "../model/calculation-limits";

type Header = Pick<SheetObject, "id" | "kind" | "name" | "sheetId" | "anchor" | "zIndex">;
/** Validate object ownership and geometry without normalizing away invalid
 * persisted values. Chart/image/slicer payload decoding remains separate. */
export function decodeDocumentObjectHeaders(input: unknown,
  sheets: Readonly<Record<string, {readonly gridRows: number; readonly gridCols: number}>>, budget: CalculationBudget) {
  if (!input || typeof input !== "object" || Array.isArray(input)
    || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid sheet-object catalog.");
  const entries = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(entries);
  budget.charge("maxMaterializedCells", keys.length);
  const headers: Record<string, Immutable<Header>> = Object.create(null);
  for (const key of keys) {
    if (typeof key !== "string" || !key.trim() || !("value" in entries[key])) throw new TypeError("Invalid sheet-object entry.");
    const object = readDocumentRecord(entries[key].value, ["id", "kind", "name", "sheetId", "anchor", "zIndex", "chart", "image", "slicer"]);
    if (object.id !== key || typeof object.name !== "string" || !object.name.trim()
      || typeof object.sheetId !== "string" || !Object.hasOwn(sheets, object.sheetId)
      || object.kind !== "chart" && object.kind !== "image" && object.kind !== "slicer"
      || typeof object.zIndex !== "number" || !Number.isSafeInteger(object.zIndex) || object.zIndex < 0) throw new TypeError("Invalid sheet-object owner metadata.");
    for (const field of ["chart", "image", "slicer"]) {
      if (field !== object.kind && object[field] !== undefined) throw new TypeError("Mixed sheet-object payload kinds.");
    }
    const anchor = readDocumentRecord(object.anchor, ["cell", "offsetX", "offsetY", "width", "height"]);
    const cell = readDocumentRecord(anchor.cell, ["row", "col"]), sheet = sheets[object.sheetId];
    if (typeof cell.row !== "number" || !Number.isSafeInteger(cell.row) || cell.row < 0 || cell.row >= sheet.gridRows
      || typeof cell.col !== "number" || !Number.isSafeInteger(cell.col) || cell.col < 0 || cell.col >= sheet.gridCols) throw new TypeError("Invalid sheet-object anchor cell.");
    for (const field of ["offsetX", "offsetY", "width", "height"] as const) {
      const value = anchor[field];
      if (typeof value !== "number" || !Number.isSafeInteger(value) || (field === "width" || field === "height") && value < 24) throw new TypeError("Invalid sheet-object anchor geometry.");
    }
    headers[key] = ownData({id: key, kind: object.kind, name: object.name, sheetId: object.sheetId, zIndex: object.zIndex,
      anchor: {cell: {row: cell.row, col: cell.col}, offsetX: anchor.offsetX as number, offsetY: anchor.offsetY as number,
        width: anchor.width as number, height: anchor.height as number}});
  }
  return ownData(headers);
}
