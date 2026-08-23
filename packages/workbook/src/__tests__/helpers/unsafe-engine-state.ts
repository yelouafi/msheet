import type { SpreadsheetDocumentState } from "../../workbook-kernel-shared";
import type { WorkbookKernel } from "../../WorkbookKernel";

/**
 * Test-only escape hatch for constructing malformed/hostile persisted state.
 * Production code must use SpreadsheetEngine commands or replaceDocument().
 */
export function unsafeGetMutableEngineStateForTest(
  engine: WorkbookKernel,
): SpreadsheetDocumentState {
  return engine.state;
}
