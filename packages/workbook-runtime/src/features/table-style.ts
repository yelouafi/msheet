import type { SpreadsheetTableStyleOptions } from "@msheet/core/types";
import type {AuthoredTable} from "../model/workbook";
import { normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";

/** Header visibility is presentation, not header-row ownership or geometry.
 * Hiding it removes filter criteria and buttons; root orchestration updates
 * resulting row visibility and formulas before publishing the new version. */
export function prepareTableStyle(table: Immutable<AuthoredTable>, options: Immutable<Partial<SpreadsheetTableStyleOptions>>) {
  if (!options || typeof options !== "object" || Array.isArray(options)) throw new TypeError("Expected table style options.");
  const current = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
  for (const [key, value] of Object.entries(options)) {
    if (!Object.hasOwn(current, key) || typeof value !== "boolean") throw new TypeError("Expected supported boolean table style options.");
  }
  const style = {...current, ...options};
  if (!style.showHeaderRow) style.showFilterButtons = false;
  const clearFilter = !style.showHeaderRow && table.filter !== undefined;
  if (equalData(style, current) && !clearFilter) return table;
  const {filter, ...rest} = table;
  return ownData({...rest, style, ...(!clearFilter && filter ? {filter} : {})});
}
