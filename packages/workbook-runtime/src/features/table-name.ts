import { isValidSpreadsheetTableName, normalizeSpreadsheetTableNameKey } from "@msheet/core/tables";
import type { CommandRejection } from "../command-rejection";

/** Existing table names and defined names share the workbook name namespace. */
export function prepareTableName(requested: string, occupied: readonly string[]): {status: "prepared"; name: string} | CommandRejection {
  const name = typeof requested === "string" ? requested.trim() : "";
  const key = normalizeSpreadsheetTableNameKey(name);
  if (!isValidSpreadsheetTableName(name) || occupied.some(other => normalizeSpreadsheetTableNameKey(other) === key))
    return {status: "rejected", code: "invalidTableName", message: "Table name is invalid or already used."};
  return {status: "prepared", name};
}
