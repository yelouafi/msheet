import type { WorksheetProtection } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import { readDocumentRecord } from "../model/document-record";
import { decodeDocumentProtection } from "./document-protection";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CommandRejection } from "../command-rejection";

export type WorksheetProtectionDefinition = Omit<WorksheetProtection, "verifier">;
type Result = {status: "prepared"; protection: Immutable<WorksheetProtection> | undefined} | {status: "unchanged"} | CommandRejection;

/** Enabling protection is an explicit policy replacement on an unprotected
 * sheet. Existing protected policies must first be explicitly removed. */
export function prepareSheetProtection(current: Immutable<WorksheetProtection> | undefined,
  command: {readonly kind: "sheet.protect"; readonly definition: Immutable<WorksheetProtectionDefinition>} | {readonly kind: "sheet.unprotect"},
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget): Result {
  if (command.kind === "sheet.unprotect") {
    if (!current) return {status: "unchanged"};
    if (current.verifier) return {status: "rejected", code: "protectionVerificationRequired", message: "This worksheet requires verified protection removal."};
    return {status: "prepared", protection: undefined};
  }
  const fields = readDocumentRecord(command.definition, ["permissions", "editableRanges"]);
  const protection = decodeDocumentProtection(fields, grid, budget);
  if (current && equalData(current, protection)) return {status: "unchanged"};
  if (current) return {status: "rejected", code: "worksheetProtected", message: "Remove existing protection before changing its policy."};
  return {status: "prepared", protection};
}
