import type { SpreadsheetSession } from "@msheet/session";
import {
  getSpreadsheetRuntime,
  subscribeCurrentSpreadsheetRuntimeInvalidation,
  type SpreadsheetRuntime,
  type SpreadsheetRuntimeInvalidationListener,
} from "./spreadsheet-runtime";

export interface SpreadsheetSessionRuntimeBinding {
  interaction: SpreadsheetRuntime["interaction"];
  session: SpreadsheetSession;
}

export function getSpreadsheetSessionRuntimeBinding(): SpreadsheetSessionRuntimeBinding {
  const runtime = getSpreadsheetRuntime();

  return {
    interaction: runtime.interaction,
    session: runtime.session,
  };
}

/** Keeps host-owned workbook identity available to headless formula semantics. */
export function syncSpreadsheetRuntimeWorkbookName(name: string | null): void {
  getSpreadsheetRuntime().engine.setWorkbookName(name);
}

export function subscribeSpreadsheetSessionRuntimeInvalidation(
  listener: SpreadsheetRuntimeInvalidationListener,
): () => void {
  return subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
}
