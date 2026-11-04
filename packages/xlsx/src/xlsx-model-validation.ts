import type { XlsxCoreWorkbookRecord } from "./xlsx-core-records";
import { XlsxWorkbookFormatError } from "./xlsx-workbook";

const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function validateFrozenPaneCount(
  value: number,
  maximum: number,
  label: string,
  sheetName: string,
): void {
  if (!Number.isInteger(value) || value < 0 || value >= maximum) {
    invalidFile(
      `Worksheet ${JSON.stringify(sheetName)} ${label} must be a non-negative integer within the XLSX grid.`,
    );
  }
}

/** Validates public model invariants that must hold before any XLSX parts are serialized. */
export function validateXlsxCoreWorkbookModel(workbook: XlsxCoreWorkbookRecord): void {
  for (const sheet of workbook.sheets) {
    if (sheet.defaultRowHeight !== undefined
      && (!Number.isFinite(sheet.defaultRowHeight) || sheet.defaultRowHeight < 0)) {
      invalidFile("A default row height must be a non-negative number.");
    }
    validateFrozenPaneCount(
      sheet.frozenRows,
      MAX_XLSX_ROWS,
      "frozen-row count",
      sheet.name,
    );
    validateFrozenPaneCount(
      sheet.frozenColumns,
      MAX_XLSX_COLUMNS,
      "frozen-column count",
      sheet.name,
    );
  }
}
