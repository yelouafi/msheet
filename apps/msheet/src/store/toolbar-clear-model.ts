import type { SpreadsheetToolbarClearCommand } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function dispatchToolbarClearCommand(
  command: SpreadsheetToolbarClearCommand,
): boolean {
  return session.dispatchToolbarClearCommand(command);
}
