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

export function subscribeSpreadsheetSessionRuntimeInvalidation(
  listener: SpreadsheetRuntimeInvalidationListener,
): () => void {
  return subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
}
