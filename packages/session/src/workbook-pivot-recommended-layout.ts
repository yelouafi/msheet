import {isNumericValue, numericToApproxNumber} from "@msheet/core/numeric";
import type {CellRange} from "@msheet/core/types";
import type {WorkbookSnapshot} from "@msheet/workbook-runtime";

/** Bounded sample: the recommendation reads at most this many data rows. */
export const WORKBOOK_PIVOT_RECOMMENDATION_SAMPLE_ROWS = 1000;
/** Below this many sampled rows nothing is ID-like: in a small source every value is distinct by chance. */
export const WORKBOOK_PIVOT_ID_RULE_MIN_ROWS = 20;
/** Year-like columns have at most this many distinct values (and at most half the rows). */
const YEAR_LIKE_MAX_DISTINCT = 12;

interface Field {readonly id: string; readonly name: string; readonly kind?: string; readonly sourceColumn?: number}

/**
 * Per-field facts from a bounded sample of the source's data rows (text and number fields only):
 * - ID-like text: distinct in at least 90% of sampled rows;
 * - ID-like numbers: all integers, distinct in at least 90% of sampled rows, and dense ((max - min + 1) <= 2 x distinct),
 *   as sequential keys are; decimals and sparse integers (amounts) never are;
 * - neither applies below the minimum sample size;
 * - year-like numbers: all integers between 1900 and 2100 with at most min(12, rows / 2) distinct values.
 */
export function sampleWorkbookPivotFields(workbook: WorkbookSnapshot, sheetId: string, dataRange: CellRange | null, fields: readonly Field[]) {
  const first = dataRange ? Math.min(dataRange.start.row, dataRange.end.row) : 0;
  const rows = dataRange ? Math.min(Math.abs(dataRange.end.row - dataRange.start.row) + 1, WORKBOOK_PIVOT_RECOMMENDATION_SAMPLE_ROWS) : 0;
  const stats = new Map(fields.filter(field => (field.kind === "text" || field.kind === "number") && field.sourceColumn !== undefined).map(field => {
    const values = new Set<string>(); let integers = true, min = Infinity, max = -Infinity;
    for (let row = first; row < first + rows; row++) {
      const value = workbook.cell(sheetId, {row, col: field.sourceColumn!})?.value;
      if (value === null || value === undefined || value === "") continue;
      if (isNumericValue(value)) {
        const number = numericToApproxNumber(value);
        if (!Number.isInteger(number)) integers = false;
        min = Math.min(min, number); max = Math.max(max, number);
        values.add("n" + number);
      } else values.add(typeof value + ":" + String(value));
    }
    const distinct = values.size, number = field.kind === "number";
    const idLike = rows >= WORKBOOK_PIVOT_ID_RULE_MIN_ROWS && distinct >= 0.9 * rows && (!number || integers && max - min + 1 <= 2 * distinct);
    const yearLike = number && distinct > 0 && integers && min >= 1900 && max <= 2100 && distinct <= Math.min(YEAR_LIKE_MAX_DISTINCT, rows / 2);
    return [field.id, {distinct, idLike, yearLike}];
  }));
  return {rows, stats};
}

/**
 * The recommended layout of a new PivotTable (docs/ui-shell.md, "Excel decisions worth copying"), from
 * sampleWorkbookPivotFields:
 * - Rows: up to two text fields that are not ID-like, fewest distinct values first, each with at most min(50, rows / 2);
 * - Values: the first number field that is neither ID-like nor year-like, as Sum; without one, Count of the first field;
 * - no date grouping.
 */
export function recommendWorkbookPivotLayout(workbook: WorkbookSnapshot, sheetId: string, dataRange: CellRange | null, fields: readonly Field[]) {
  const {rows, stats} = sampleWorkbookPivotFields(workbook, sheetId, dataRange, fields);
  const rowFieldIds = fields.flatMap(field => {
    const stat = stats.get(field.id);
    return field.kind === "text" && stat && !stat.idLike && stat.distinct > 0 && stat.distinct <= Math.min(50, rows / 2) ? [{id: field.id, distinct: stat.distinct}] : [];
  }).sort((a, b) => a.distinct - b.distinct).slice(0, 2).map(field => field.id);
  const value = fields.find(field => {
    const stat = stats.get(field.id);
    return field.kind === "number" && stat && !stat.idLike && !stat.yearLike;
  });
  const measured = value ?? fields[0];
  return {rowFieldIds, measures: measured ? [{id: "measure-1", sourceFieldId: measured.id,
    caption: `${value ? "Sum" : "Count"} of ${measured.name}`, summarizeBy: value ? "sum" as const : "count" as const}] : []};
}
