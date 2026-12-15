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
import {addFilterLossWarnings} from "./xlsx-codec-tables-filters";
import {WarningBag} from "./xlsx-codec-shared";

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
    const warnings = new WarningBag();
    warnings.addAll(imported.warnings);
    addFilterLossWarnings(imported.document, warnings);
    return {
      document: imported.document,
      diagnostics: warnings.values().map(toDiagnostic),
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
