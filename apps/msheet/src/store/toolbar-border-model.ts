import type { SpreadsheetToolbarBorderCommand } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function dispatchToolbarBorderCommand(
  command: SpreadsheetToolbarBorderCommand,
): boolean {
  return session.dispatchToolbarBorderCommand(command);
}
