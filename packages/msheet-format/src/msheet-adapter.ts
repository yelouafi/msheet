import type { WorkbookDocument } from "@msheet/workbook";
import type {
  WorkbookExportResult,
  WorkbookFormatAdapter,
  WorkbookImportResult,
} from "@msheet/workbook-io";
import {
  NativeWorkbookFormatError,
  NATIVE_WORKBOOK_EXTENSION,
  NATIVE_WORKBOOK_MIME_TYPE,
  parseNativeWorkbook,
  serializeNativeWorkbook,
} from "./native-workbook";

const encoder = new TextEncoder();

export function writeMsheet(document: WorkbookDocument): Uint8Array {
  return encoder.encode(serializeNativeWorkbook(document));
}

export function readMsheet(bytes: Uint8Array): WorkbookDocument {
  let text: string;
  try {
    text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    throw new NativeWorkbookFormatError(
      "invalid-json",
      "The workbook file is not valid UTF-8 text.",
    );
  }
  return parseNativeWorkbook(text).document;
}

export class MsheetFormatAdapter implements WorkbookFormatAdapter<WorkbookDocument> {
  readonly format = {
    id: "msheet",
    extension: NATIVE_WORKBOOK_EXTENSION,
    mimeType: NATIVE_WORKBOOK_MIME_TYPE,
  } as const;

  async import(bytes: Uint8Array): Promise<WorkbookImportResult<WorkbookDocument>> {
    return { document: readMsheet(bytes), diagnostics: [] };
  }

  async export(document: WorkbookDocument): Promise<WorkbookExportResult> {
    return { bytes: writeMsheet(document), diagnostics: [] };
  }
}

export const msheetFormatAdapter = new MsheetFormatAdapter();
