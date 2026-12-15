import {captureWorkbookFormulaFunctionPacks} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeMsheetAdapterOptions} from "@msheet/msheet-format/runtime";
import {XLSX_WORKBOOK_MIME_TYPE} from "@msheet/workbook-xlsx/format";
import {captureWorkbookNumericBackend} from "@msheet/workbook-runtime";

export type WorkbookFileFormat = "msheet" | "xlsx";
export interface WorkbookFileDiagnostic {readonly code: string; readonly message: string; readonly sheetName?: string}
export function workbookFileFormat(file: {name?: string; type?: string}): WorkbookFileFormat {
  return file.name?.toLowerCase().endsWith(".xlsx") || file.type === XLSX_WORKBOOK_MIME_TYPE ? "xlsx" : "msheet";
}
export function createWorkbookFileFormats(options: RuntimeMsheetAdapterOptions) {
  const captured = {...options, formulaFunctionPacks: undefined, numericBackend: options.numericBackend === undefined ? undefined : captureWorkbookNumericBackend(options.numericBackend),
    calculationLimits: options.calculationLimits === undefined ? undefined : {...options.calculationLimits},
    capturedFormulaFunctionPacks: options.capturedFormulaFunctionPacks ?? (options.formulaFunctionPacks === undefined ? undefined : captureWorkbookFormulaFunctionPacks(options.formulaFunctionPacks))};
  // Opening a native file recomputes silently; the adapter applies this to import only, never export.
  const native = new RuntimeMsheetFormatAdapter({...captured, resultAgreement: "recompute"});
  let xlsx: Promise<import("@msheet/workbook-xlsx/runtime").RuntimeWorkbookXlsxAdapter> | undefined;
  return async (format: WorkbookFileFormat) => {
    if (format === "msheet") return native;
    xlsx ??= import("@msheet/workbook-xlsx/runtime").then(({RuntimeWorkbookXlsxAdapter}) => new RuntimeWorkbookXlsxAdapter(captured))
      .catch(error => {xlsx = undefined; throw error;});
    return xlsx;
  };
}
