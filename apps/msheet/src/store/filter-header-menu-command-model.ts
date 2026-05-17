import type { FilterHeaderMenuCommand } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function dispatchFilterHeaderMenuCommand(
  command: FilterHeaderMenuCommand,
): boolean {
  return session.dispatchFilterHeaderMenuCommand(command);
}
