import type { SpreadsheetToolbarFilterCommand } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function dispatchToolbarFilterCommand(
  command: SpreadsheetToolbarFilterCommand,
): boolean {
  return session.dispatchToolbarFilterCommand(command);
}
