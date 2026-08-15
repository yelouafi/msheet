import type { SpreadsheetEngine } from "@msheet/workbook";
import {
  NATIVE_WORKBOOK_EXTENSION,
  NATIVE_WORKBOOK_MIME_TYPE,
  serializeNativeWorkbook,
} from "@msheet/workbook";

export interface SpreadsheetNativeWorkbookExport {
  extension: typeof NATIVE_WORKBOOK_EXTENSION;
  mimeType: typeof NATIVE_WORKBOOK_MIME_TYPE;
  text: string;
}

export interface SpreadsheetNativeWorkbookSessionApi {
  createExport(): SpreadsheetNativeWorkbookExport;
}

export class NativeWorkbookSessionFacet implements SpreadsheetNativeWorkbookSessionApi {
  constructor(private readonly engine: SpreadsheetEngine) {}

  createExport(): SpreadsheetNativeWorkbookExport {
    return {
      extension: NATIVE_WORKBOOK_EXTENSION,
      mimeType: NATIVE_WORKBOOK_MIME_TYPE,
      text: serializeNativeWorkbook(this.engine.createPersistedState()),
    };
  }
}
