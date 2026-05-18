import { getSpreadsheetRuntime } from "./spreadsheet-runtime";

export function getGridRendererRuntimeBinding() {
  const runtime = getSpreadsheetRuntime();

  return {
    interaction: runtime.interaction,
    invalidation: {
      subscribeRendererInvalidation: runtime.subscribeInvalidation,
    },
    session: runtime.session,
  };
}
