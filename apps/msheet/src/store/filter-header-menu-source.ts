import type { SpreadsheetFilterHeaderMenuSource } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function setActiveFilterHeaderMenuSource(
  source: SpreadsheetFilterHeaderMenuSource | null,
): void {
  session.setActiveFilterHeaderMenuSource(source);
}
