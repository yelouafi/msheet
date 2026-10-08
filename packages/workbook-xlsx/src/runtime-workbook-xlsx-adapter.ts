import {captureWorkbookFormulaFunctionPacks} from "@msheet/workbook-runtime";
import type {WorkbookFormatAdapter} from "@msheet/workbook-io";
import {createOwnedNumericBackend} from "@msheet/core/numeric";
import type {WorkbookLoadOptions, WorkbookSnapshot} from "@msheet/workbook-runtime";
import {XLSX_WORKBOOK_EXTENSION, XLSX_WORKBOOK_MIME_TYPE} from "@msheet/xlsx";
import type {WorkbookXlsxDiagnostic} from "./workbook-xlsx-adapter";
import {parseRuntimeXlsxWorkbook} from "./runtime-xlsx-import";
import {serializeRuntimeXlsxWorkbook} from "./runtime-xlsx-export";

export class RuntimeWorkbookXlsxAdapter implements WorkbookFormatAdapter<ReturnType<WorkbookSnapshot["document"]>, WorkbookXlsxDiagnostic> {
  readonly format = {id: "xlsx", extension: XLSX_WORKBOOK_EXTENSION, mimeType: XLSX_WORKBOOK_MIME_TYPE} as const;
  readonly #options: WorkbookLoadOptions;
  constructor(options: WorkbookLoadOptions = {}) {
    this.#options = {numericBackend: options.numericBackend === undefined ? undefined : createOwnedNumericBackend(options.numericBackend),
      calculationLimits: options.calculationLimits === undefined ? undefined : {...options.calculationLimits},
      capturedFormulaFunctionPacks: options.capturedFormulaFunctionPacks ?? (options.formulaFunctionPacks === undefined ? undefined : captureWorkbookFormulaFunctionPacks(options.formulaFunctionPacks))};
  }
  async import(bytes: Uint8Array) {
    const imported = await parseRuntimeXlsxWorkbook(bytes, this.#options);
    return {document: imported.document, diagnostics: imported.warnings.map(warning => ({severity: "warning" as const, ...warning}))};
  }
  async export(document: ReturnType<WorkbookSnapshot["document"]>) {
    const exported = await serializeRuntimeXlsxWorkbook(document, this.#options);
    return {bytes: exported.bytes, diagnostics: exported.warnings.map(warning => ({severity: "warning" as const, ...warning}))};
  }
}
