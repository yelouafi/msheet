import type { XlsxBridgeDocument } from "./xlsx-bridge-document";
import type {
  WorkbookFormatAdapter,
  WorkbookFormatDiagnostic,
  WorkbookImportResult,
  WorkbookExportResult,
} from "@msheet/workbook-io";
import {
  XLSX_WORKBOOK_EXTENSION,
  XLSX_WORKBOOK_MIME_TYPE,
  type XlsxCompatibilityWarning,
  type XlsxCompatibilityWarningCode,
} from "@msheet/xlsx";
import { parseXlsxWorkbook, serializeXlsxWorkbook } from "./xlsx-codec";

export interface WorkbookXlsxDiagnostic extends WorkbookFormatDiagnostic {
  severity: "warning";
  code: XlsxCompatibilityWarningCode;
}

function toDiagnostic(warning: XlsxCompatibilityWarning): WorkbookXlsxDiagnostic {
  return { severity: "warning", ...warning };
}

export class WorkbookXlsxAdapter implements WorkbookFormatAdapter<XlsxBridgeDocument, WorkbookXlsxDiagnostic> {
  readonly format = {
    id: "xlsx",
    extension: XLSX_WORKBOOK_EXTENSION,
    mimeType: XLSX_WORKBOOK_MIME_TYPE,
  } as const;

  async import(bytes: Uint8Array): Promise<WorkbookImportResult<XlsxBridgeDocument, WorkbookXlsxDiagnostic>> {
    const imported = await parseXlsxWorkbook(bytes);
    return {
      document: imported.document,
      diagnostics: imported.warnings.map(toDiagnostic),
    };
  }

  async export(
    document: XlsxBridgeDocument,
  ): Promise<WorkbookExportResult<WorkbookXlsxDiagnostic>> {
    const exported = await serializeXlsxWorkbook(document);
    return {
      bytes: exported.bytes,
      diagnostics: exported.warnings.map(toDiagnostic),
    };
  }
}

export const workbookXlsxAdapter = new WorkbookXlsxAdapter();
