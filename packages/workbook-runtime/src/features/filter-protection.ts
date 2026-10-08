import type { WorksheetProtection, CellRange } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { CommandRejection } from "../command-rejection";
import { equalData } from "../internal/equal-data";

interface FilterGeometry {readonly range: Immutable<CellRange>; readonly hasHeaders: boolean; readonly hasTotals: boolean}
/** AutoFilter permission permits criteria changes on an existing filter, not
 * creating/removing a filter or redefining which cells it owns. */
export function checkFilterProtection(protection: Immutable<WorksheetProtection> | undefined, operation: "criteria" | "remove",
  exists: boolean, geometry?: {readonly current: FilterGeometry; readonly next: FilterGeometry}): CommandRejection | undefined {
  if (!protection) return undefined;
  if (operation === "remove" && !exists) return undefined;
  if (operation === "criteria" && exists && protection.permissions.autoFilter
    && (!geometry || equalData(geometry.current, geometry.next))) return undefined;
  return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit changing this filter."};
}
