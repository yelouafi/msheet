import type { SpreadsheetToolbarFreezePaneCommand } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function dispatchToolbarFreezePaneCommand(
  command: SpreadsheetToolbarFreezePaneCommand,
): boolean {
  return session.dispatchToolbarFreezePaneCommand(command);
}
