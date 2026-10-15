import {planAuthoredCellPages} from "../../../../workbook-runtime/src/authored-cell-pages";
import {planOrderedStoredCells} from "../../../../workbook-runtime/src/internal/cell-store";
import {createLoadBudget, resolveCalculationLimits} from "../../../../workbook-runtime/src/model/calculation-limits";
import {decodeNativeDocumentV5} from "../../native-document-v5";
import {NativeWorkbookFormatError} from "../../native-envelope";

/** Tests needing authored records inspect runtime-validated pages; production
 * native decoding keeps them packed through ordinary runtime preparation. */
export function decodeNativeAuthoredForTest(wire: unknown) {
  const decoded = decodeNativeDocumentV5(wire);
  try {
    return {...decoded, authored: {...decoded.authored, sheets: Object.fromEntries(Object.entries(decoded.authored.sheets).map(([id, sheet]) => {
      const plan = planAuthoredCellPages(sheet.cells, {rows: Number.MAX_SAFE_INTEGER, cols: Number.MAX_SAFE_INTEGER}, createLoadBudget(resolveCalculationLimits()));
      let step = plan.next(); while (!step.done) step = plan.next();
      const ordered = planOrderedStoredCells(step.value, false); let next = ordered.next(); while (!next.done) next = ordered.next();
      return [id, {...sheet, cells: Array.from(next.value, ([row, col, data]) => ({row, col, data}))}];
    }))}};
  } catch (error) {
    if (error instanceof TypeError) throw new NativeWorkbookFormatError("invalid-document", error.message);
    throw error;
  }
}
