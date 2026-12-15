import {cellKey, coordToLabel, labelToCoord, sheetCellKey} from "@msheet/core/cell-address";
import type {WorkbookDocumentReader} from "@msheet/workbook-runtime";
import type {DecodedXlsxWorkbook, XlsxCoreCellValue} from "@msheet/xlsx";
import {hasExternalDefinedNameReference} from "./defined-name-external-reference";
import {cellValueToCore, coreCellToCellData} from "./xlsx-codec-cells-styles";
import type {WarningBag} from "./xlsx-codec-shared";

const FORMULA_RESULT_RELATIVE_TOLERANCE = 1e-9;
const FORMULA_RESULT_NEAR_ZERO = 1e-12;
const unsupportedCachedErrors = new Set(["#GETTING_DATA", "#BUSY!", "#CONNECT!", "#BLOCKED!", "#FIELD!", "#UNKNOWN!"]);
function skipCache(value: XlsxCoreCellValue | undefined) {
  return value === undefined || value.kind === "date" || value.kind === "error" && unsupportedCachedErrors.has(value.value);
}
function equalResults(cached: XlsxCoreCellValue, computed: XlsxCoreCellValue | undefined) {
  if (cached.kind !== computed?.kind) return false;
  if (cached.kind === "number" && computed.kind === "number") {
    const a = cached.value, b = computed.value;
    return a === b || Math.abs(a - b) <= FORMULA_RESULT_RELATIVE_TOLERANCE * Math.max(Math.abs(a), Math.abs(b))
      || Math.abs(a) < FORMULA_RESULT_NEAR_ZERO && Math.abs(b) < FORMULA_RESULT_NEAR_ZERO;
  }
  return cached.value === computed.value;
}

/** Regional punctuation may change, but digits and all other text must agree. */
export function isRegionalSeparatorDifference(cached: unknown, computed: unknown): boolean {
  return typeof cached === "string" && typeof computed === "string" && cached !== computed
    && /[0-9]/.test(cached) && /[0-9]/.test(computed)
    && cached.replace(/[^0-9]/g, "") === computed.replace(/[^0-9]/g, "")
    && cached.replace(/[., \u00a0\u202f']/g, "") === computed.replace(/[., \u00a0\u202f']/g, "");
}

/** Comparison is diagnostic only, over the final calculated import snapshot. */
export function compareFormulaResults(raw: DecodedXlsxWorkbook, reader: WorkbookDocumentReader, warnings: WarningBag): void {
  const workbook = raw.workbook;
  // The reader emits this typed code from externalReferences/externalLink
  // relationships, before semantic mapping. Never inspect diagnostic wording.
  const externalParts = raw.warnings.some(warning => warning.code === "external-links");
  const externalExpressions = workbook.definedNames?.some(name => hasExternalDefinedNameReference(name.expression))
    || workbook.sheets.some(sheet => sheet.cells.some(cell => cell.formula?.expression && hasExternalDefinedNameReference(cell.formula.expression)));
  if (workbook.fullCalculationOnLoad || workbook.calculationMode === "manual" || externalParts || externalExpressions) return;
  const volatile = new Set(reader.volatileDependentFormulas().map(cell => sheetCellKey(cell.sheetId, cell.row, cell.col)));
  let regionalDifference = false, otherDigitTextDifference = false;
  for (const [index, sheet] of workbook.sheets.entries()) {
    const sheetId = reader.document.sheetOrder[index];
    const cells = new Map(sheet.cells.map(cell => [cellKey(cell.row, cell.col), cell]));
    const calculated = new Map([...reader.document.results.cells[sheetId]].map(cell => [cellKey(cell.row, cell.col), cell.data]));
    const differences: {row: number; col: number}[] = [];
    for (const anchor of sheet.cells) {
      if (!anchor.formula?.expression || anchor.formula.kind === "data-table"
        || volatile.has(sheetCellKey(sheetId, anchor.row, anchor.col))) continue;
      const computed = calculated.get(cellKey(anchor.row, anchor.col));
      const spill = computed?.spill?.kind === "anchor" ? computed.spill : undefined;
      const fileRange = anchor.formula.reference?.split(":").map(label => labelToCoord(label.replaceAll("$", ""))!);
      const fileStart = fileRange?.[0] ?? anchor, fileEnd = fileRange?.[1] ?? fileStart;
      const runtimeEnd = {row: anchor.row + (spill?.height ?? 1) - 1, col: anchor.col + (spill?.width ?? 1) - 1};
      let differs = false;
      for (let row = Math.min(anchor.row, fileStart.row); row <= Math.max(runtimeEnd.row, fileEnd.row) && !differs; row++) {
        for (let col = Math.min(anchor.col, fileStart.col); col <= Math.max(runtimeEnd.col, fileEnd.col); col++) {
          // The union can be L-shaped when one spill is wider and the other taller.
          const inFile = row >= fileStart.row && row <= fileEnd.row && col >= fileStart.col && col <= fileEnd.col;
          const inRuntime = row >= anchor.row && row <= runtimeEnd.row && col >= anchor.col && col <= runtimeEnd.col;
          if (!inFile && !inRuntime) continue;
          const fileCell = cells.get(cellKey(row, col));
          const cached = fileCell?.value;
          if (skipCache(cached)) continue;
          // Reuse import's date-system mapping so calendar dates share the
          // runtime epoch, while ordinary numbers and time fractions stay raw.
          const comparableCache = cached!.kind === "number"
            ? cellValueToCore(coreCellToCellData(fileCell!, warnings, sheet.name,
              workbook.styles[fileCell!.styleIndex ?? 0] ?? {}, workbook.dateSystem)?.value ?? null)!
            : cached!;
          const value = calculated.get(cellKey(row, col))?.value ?? null;
          const comparableValue = cellValueToCore(value);
          if (!equalResults(comparableCache, comparableValue)) {
            // Keep the first differing pair for each formula, including spills.
            if (comparableCache.kind === "string" && comparableValue?.kind === "string"
              && /[0-9]/.test(comparableCache.value) && /[0-9]/.test(comparableValue.value)) {
              if (isRegionalSeparatorDifference(comparableCache.value, comparableValue.value)) regionalDifference = true;
              else otherDigitTextDifference = true;
            }
            differs = true;
            break;
          }
        }
      }
      if (differs) differences.push({row: anchor.row, col: anchor.col});
    }
    if (differences.length) {
      differences.sort((a, b) => a.row - b.row || a.col - b.col);
      const examples = differences.slice(0, 5).map(coordToLabel).join(", ");
      warnings.add("formula-result", `${differences.length} formula(s) compute differently than the results saved in the file (for example ${examples}). msheet shows its own results.`, sheet.name);
    }
  }
  if (regionalDifference && !otherDigitTextDifference) {
    warnings.add("regional-settings-hint", "The file appears to have been calculated with different decimal/thousands separators. Check the workbook's regional settings.");
  }
}
