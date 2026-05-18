import type {
  SpreadsheetToolbarTableCommand,
} from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function dispatchToolbarTableCommand(
  command: SpreadsheetToolbarTableCommand,
): boolean {
  return session.dispatchToolbarTableCommand(command);
}
