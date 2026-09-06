import type { WorkbookDocument } from "@msheet/workbook";

export type WorkbookFormatDiagnosticSeverity = "warning" | "error";

export interface WorkbookFormatDiagnostic {
  severity: WorkbookFormatDiagnosticSeverity;
  code: string;
  message: string;
  sheetName?: string;
}

export interface WorkbookFormatDescriptor {
  id: string;
  extension: `.${string}`;
  mimeType: string;
}

export interface WorkbookImportResult<
  Diagnostic extends WorkbookFormatDiagnostic = WorkbookFormatDiagnostic,
  Document = WorkbookDocument,
> {
  document: Document;
  diagnostics: Diagnostic[];
}

export interface WorkbookExportResult<
  Diagnostic extends WorkbookFormatDiagnostic = WorkbookFormatDiagnostic,
> {
  bytes: Uint8Array;
  diagnostics: Diagnostic[];
}

/** Headless bridge between a file format and the canonical workbook document. */
export interface WorkbookFormatAdapter<
  Diagnostic extends WorkbookFormatDiagnostic = WorkbookFormatDiagnostic,
  Document = WorkbookDocument,
> {
  readonly format: WorkbookFormatDescriptor;
  import(bytes: Uint8Array): Promise<WorkbookImportResult<Diagnostic, Document>>;
  export(document: Document): Promise<WorkbookExportResult<Diagnostic>>;
}
