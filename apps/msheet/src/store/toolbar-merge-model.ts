import type { SpreadsheetToolbarMergeCommand } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function dispatchToolbarMergeCommand(
  command: SpreadsheetToolbarMergeCommand,
): boolean {
  return session.dispatchToolbarMergeCommand(command);
}
