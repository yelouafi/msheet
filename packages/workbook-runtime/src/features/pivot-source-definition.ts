import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import { createPivotRegionSource, createPivotRangeSource, createPivotTableSource, PivotSourceResolutionError } from "@msheet/pivot";
import type { PivotSourceDefinition } from "../commands";
import type { PivotSource } from "../model/workbook";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CommandRejection } from "../command-rejection";

/** Normalize a source descriptor without querying any workbook stores. */
export function preparePivotSourceDefinition(id: string, revision: number, input: Immutable<PivotSourceDefinition>):
  CommandRejection | {readonly status: "prepared"; readonly source: Immutable<PivotSource>} {
  const reject = (message: string): CommandRejection => ({status: "rejected", code: "invalidPivotSource", message});
  if (!input || typeof input !== "object") return reject("Expected a Pivot source descriptor.");
  if (input.refreshPolicy !== undefined && input.refreshPolicy !== "manual" && input.refreshPolicy !== "onSourceChange") return reject("Invalid refresh policy.");
  try {
    if (input.kind === "region") {
      const source = createPivotRegionSource({...input, id, fields: input.fields.map(field => ({...field}))}, {rows: MAX_ROWS, cols: MAX_COLS});
      return {status: "prepared", source: ownData({...source, revision})};
    }
    if (input.kind === "range") {
      if (typeof input.sheetId !== "string" || !input.range?.start || !input.range.end || !Array.isArray(input.fieldIds)) return reject("Range sources require a sheet, range and field IDs.");
      if (![input.range.start.row, input.range.start.col, input.range.end.row, input.range.end.col].every(value => Number.isSafeInteger(value) && value >= 0)
        || input.fieldIds.some(field => typeof field !== "string" || !field.length)) return reject("Invalid range coordinates or field IDs.");
      return {status: "prepared", source: ownData({...createPivotRangeSource({...input, id}), revision, refreshPolicy: input.refreshPolicy ?? "manual"})};
    }
    if (input.kind === "table") {
      if (typeof input.tableId !== "string") return reject("Table sources require a table ID.");
      return {status: "prepared", source: ownData({...createPivotTableSource({...input, id}), revision, refreshPolicy: input.refreshPolicy ?? "manual"})};
    }
    return reject("Unknown Pivot source kind.");
  } catch (error) {
    if (error instanceof TypeError) return reject("Invalid source descriptor shape.");
    if (error instanceof PivotSourceResolutionError) return {status: "rejected", code: error.code, message: error.message};
    throw error;
  }
}
