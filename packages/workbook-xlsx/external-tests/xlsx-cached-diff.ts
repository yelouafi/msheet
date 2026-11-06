import {cellKey, coordToLabel} from "@msheet/core/cell-address";
import {readOoxmlArchive} from "@msheet/ooxml";
import type {WorkbookDocument, WorkbookLoadOptions, WorkbookSettings} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter, type RuntimeXlsxImportOptions} from "@msheet/workbook-xlsx/runtime";
import {decodeXlsxCoreWorkbook, type XlsxCoreCellValue} from "@msheet/xlsx";

import {isRegionalSeparatorDifference} from "../src/runtime-xlsx-formula-results";

export type DiffValue = XlsxCoreCellValue | {readonly kind: "blank"};
export interface DiffSample {
  sheet: string;
  cell: string;
  formula: string;
  excel: DiffValue;
  msheet: DiffValue;
}
export interface Report {
  importSettings: Omit<WorkbookSettings, "workbookName">;
  totalFormulaCells: number;
  compared: number;
  skipped: Record<string, number>;
  differing: number;
  /** Error-vs-value keys include the msheet error text, e.g. error-vs-value:#DIV/0!. */
  byCategory: Record<string, {count: number; samples: DiffSample[]}>;
}
export interface CompareOptions {
  formulaFunctionPacks: NonNullable<WorkbookLoadOptions["formulaFunctionPacks"]>;
  sampleLimit?: number;
  importSettings?: RuntimeXlsxImportOptions["importSettings"];
}

function equal(excel: DiffValue, msheet: DiffValue): boolean {
  if (excel.kind === "string" && excel.value === "" && msheet.kind === "blank") return true;
  if (excel.kind === "blank" || msheet.kind === "blank") return excel.kind === msheet.kind;
  if (excel.kind !== msheet.kind) return false;
  if (excel.kind === "number" && msheet.kind === "number") {
    const a = excel.value, b = msheet.value;
    if (a === b) return true;
    if (Number.isInteger(a) && Number.isInteger(b)) return false;
    return Math.abs(a - b) <= 1e-9 * Math.max(Math.abs(a), Math.abs(b));
  }
  return excel.value === msheet.value;
}

export function isErrorVsValue(excel: DiffValue, msheet: DiffValue): boolean {
  return msheet.kind === "error" && excel.kind !== "error";
}
export function isValueVsError(excel: DiffValue, msheet: DiffValue): boolean {
  return excel.kind === "error" && msheet.kind !== "error";
}
export function isBlankVsZero(excel: DiffValue, msheet: DiffValue): boolean {
  return excel.kind === "number" && excel.value === 0 && msheet.kind === "blank";
}
export function isDecimalSeparator(excel: DiffValue, msheet: DiffValue): boolean {
  return excel.kind === "string" && msheet.kind === "string" && isRegionalSeparatorDifference(excel.value, msheet.value);
}
export function isNumberMismatch(excel: DiffValue, msheet: DiffValue): boolean {
  return excel.kind === "number" && msheet.kind === "number" && !equal(excel, msheet);
}
export function isTextMismatch(excel: DiffValue, msheet: DiffValue): boolean {
  return excel.kind === "string" && msheet.kind === "string" && !equal(excel, msheet);
}
/** Final fallback also covers unequal booleans and unequal error texts. */
export function isTypeMismatch(excel: DiffValue, msheet: DiffValue): boolean {
  return !equal(excel, msheet) && !isNumberMismatch(excel, msheet) && !isTextMismatch(excel, msheet);
}

const categories = [
  ["error-vs-value", isErrorVsValue],
  ["value-vs-error", isValueVsError],
  ["blank-vs-zero", isBlankVsZero],
  ["decimal-separator", isDecimalSeparator],
  ["number-mismatch", isNumberMismatch],
  ["text-mismatch", isTextMismatch],
  ["type-mismatch", isTypeMismatch],
] as const;

type ResultValue = WorkbookDocument["results"]["cells"][string][number]["data"]["value"];
function normalizeResult(value: ResultValue | undefined): DiffValue {
  if (value == null) return {kind: "blank"};
  if (typeof value === "string") return {kind: "string", value};
  if (typeof value === "boolean") return {kind: "boolean", value};
  if (value.kind === "error") return {kind: "error", value: value.type};
  return {kind: "number", value: value.value};
}

/** Local, in-memory comparison. Dates retain the decoder's ISO string and date
 * kind; they are not guessed into serials (numeric caches remain numeric).
 * Only ordinary, expanded shared and classic array formula records are mapped. */
export async function compareXlsxCachedResults(bytes: Uint8Array, options: CompareOptions): Promise<Report> {
  const sampleLimit = options.sampleLimit ?? 5;
  if (!Number.isSafeInteger(sampleLimit) || sampleLimit < 0) throw new RangeError("sampleLimit must be a non-negative safe integer.");
  const {workbook} = decodeXlsxCoreWorkbook(await readOoxmlArchive(bytes));
  const {document} = await new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: options.formulaFunctionPacks, importSettings: options.importSettings}).import(bytes);
  const {workbookName: _name, ...importSettings} = document.settings;
  const report: Report = {importSettings, totalFormulaCells: 0, compared: 0, skipped: {}, differing: 0, byCategory: {}};
  const skip = (reason: string) => {report.skipped[reason] = (report.skipped[reason] ?? 0) + 1;};
  for (const [index, sheet] of workbook.sheets.entries()) {
    const sheetId = document.sheetOrder[index];
    const mapped = sheetId !== undefined && document.sheets[sheetId]?.name === sheet.name;
    const results = new Map((mapped ? document.results.cells[sheetId] : [])
      .map(cell => [cellKey(cell.row, cell.col), cell.data.value]));
    for (const cell of sheet.cells) {
      const formula = cell.formula;
      if (!formula) continue;
      report.totalFormulaCells++;
      if (!["ordinary", "shared", "array"].includes(formula.kind)) {skip(`formula-kind:${formula.kind}`); continue;}
      if (!formula.expression) {skip("missing-formula-expression"); continue;}
      if (!mapped) {skip("unmapped-sheet"); continue;}
      const excel: DiffValue = cell.value ?? {kind: "blank"};
      const msheet = normalizeResult(results.get(cellKey(cell.row, cell.col)));
      report.compared++;
      if (equal(excel, msheet)) continue;
      report.differing++;
      for (const [category, predicate] of categories) {
        if (!predicate(excel, msheet)) continue;
        const key = category === "error-vs-value" && msheet.kind === "error" ? `${category}:${msheet.value}` : category;
        const bucket = report.byCategory[key] ??= {count: 0, samples: []};
        bucket.count++;
        if (bucket.samples.length < sampleLimit) bucket.samples.push({sheet: sheet.name, cell: coordToLabel(cell),
          formula: formula.expression.startsWith("=") ? formula.expression : `=${formula.expression}`, excel, msheet});
        break;
      }
    }
  }
  return report;
}
