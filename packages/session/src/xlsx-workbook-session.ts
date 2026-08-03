import type { SpreadsheetEngine } from "@msheet/workbook";
import {
  serializeXlsxWorkbook,
  XLSX_WORKBOOK_EXTENSION,
  XLSX_WORKBOOK_MIME_TYPE,
  type XlsxCompatibilityWarning,
} from "@msheet/workbook";

export interface SpreadsheetXlsxWorkbookExport {
  bytes: Uint8Array;
  extension: typeof XLSX_WORKBOOK_EXTENSION;
  mimeType: typeof XLSX_WORKBOOK_MIME_TYPE;
  warnings: XlsxCompatibilityWarning[];
}

export interface SpreadsheetXlsxWorkbookSessionApi {
  createExport(): Promise<SpreadsheetXlsxWorkbookExport>;
}

export class XlsxWorkbookSessionFacet implements SpreadsheetXlsxWorkbookSessionApi {
  constructor(private readonly engine: SpreadsheetEngine) {}

  async createExport(): Promise<SpreadsheetXlsxWorkbookExport> {
    const exported = await serializeXlsxWorkbook(this.engine.createPersistedState());
    return {
      bytes: exported.bytes,
      extension: XLSX_WORKBOOK_EXTENSION,
      mimeType: XLSX_WORKBOOK_MIME_TYPE,
      warnings: exported.warnings,
    };
  }
}
