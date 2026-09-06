import type { SheetImageSpec } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { readDocumentRecord } from "../model/document-record";
import type { CalculationBudget } from "../model/calculation-limits";

const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

/** Embedded image bytes remain opaque to the workbook. Validate their canonical
 * textual envelope without decoding pixels, invoking a host codec or fetching. */
export function decodeDocumentImage(input: unknown, budget: CalculationBudget) {
  const value = readDocumentRecord(input, ["contentType", "data", "description", "title"]);
  if (value.contentType !== "image/png" && value.contentType !== "image/jpeg" && value.contentType !== "image/gif") throw new TypeError("Unsupported document image content type.");
  if (typeof value.data !== "string" || !value.data.length || value.data.length % 4 !== 0) throw new TypeError("Invalid document image base64.");
  for (const field of ["description", "title"] as const) {
    if (value[field] !== undefined && typeof value[field] !== "string") throw new TypeError("Invalid document image metadata.");
  }
  const data = value.data, padding = data.endsWith("==") ? 2 : data.endsWith("=") ? 1 : 0;
  budget.charge("maxMaterializedCells", data.length / 4 * 3 - padding);
  budget.charge("maxCellReads", data.length);
  for (let index = 0; index < data.length - padding; index++) {
    if (alphabet.indexOf(data[index]) === -1) throw new TypeError("Invalid document image base64 alphabet.");
  }
  const last = alphabet.indexOf(data[data.length - padding - 1]);
  if (padding === 2 && (last & 15) !== 0 || padding === 1 && (last & 3) !== 0) throw new TypeError("Noncanonical document image base64 padding.");
  return ownData({contentType: value.contentType, data,
    ...(value.description === undefined ? {} : {description: value.description as string}),
    ...(value.title === undefined ? {} : {title: value.title as string})} satisfies SheetImageSpec);
}
