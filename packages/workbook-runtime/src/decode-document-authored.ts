import {normalizeColorSpec, normalizeColorTheme} from "@msheet/core/colors";
import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { ownData, type Immutable } from "./internal/owned-data";
import type { AuthoredWorkbook } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentWorkbookMetadata } from "./features/document-workbook-metadata";
import { decodeDocumentNames } from "./features/document-names";
import { decodeDocumentTables } from "./features/document-tables";
import { decodeDocumentPivotSources } from "./features/document-pivot-sources";
import { decodeDocumentPivots } from "./features/document-pivots";
import { planDecodeDocumentSheets } from "./decode-document-sheets";
import { decodeDocumentObjects } from "./decode-document-objects";
import { validateDocumentSlicerFilters } from "./features/document-slicer-filters";
import { reconcileDocumentTableContent, validateDocumentTableContent } from "./features/document-table-content";
import { validateDocumentValidationSources } from "./features/document-validation-sources";

export const documentAuthoredFields = Object.freeze({sheets: true, sheetOrder: true, namedRanges: true, tables: true,
  pivotSources: true, pivotTables: true, sheetObjects: true, defaultGrid: true,
  settings: true, customColors: true, colorTheme: true, defaultTextColor: true} satisfies Record<keyof AuthoredWorkbook, true>);

/** Private authored loading stage. Catalogs are decoded in ownership order;
 * features receive only their explicit dependencies. Calculation reconstruction
 * and remaining cross-owner consistency checks must precede publication. */
export function* planDecodeDocumentAuthored(input: unknown, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend, reconcileTables?: unknown, allowPages = false) {
  const value = readDocumentRecord(input, Object.keys(documentAuthoredFields));
  const metadata = decodeDocumentWorkbookMetadata(value.settings, value.defaultGrid, value.customColors, budget);
  const decodedSheets = yield* planDecodeDocumentSheets(value.sheets, value.sheetOrder, metadata.settings.workbookName, budget, allowPages);
  let {sheets} = decodedSheets;
  const {sheetOrder, nextBorderOrder} = decodedSheets;
  for (const sheet of Object.values(sheets)) validateDocumentValidationSources(sheet.dataValidationRules ?? [], sheets, budget);
  const namedRanges = decodeDocumentNames(value.namedRanges, sheets, budget);
  budget.charge("maxMaterializedCells", Object.keys(namedRanges).length);
  let tables = decodeDocumentTables(value.tables, sheets, Object.values(namedRanges).map(name => name.name), budget);
  if (reconcileTables !== undefined) ({tables, sheets} = reconcileDocumentTableContent(tables, sheets, reconcileTables, budget));
  validateDocumentTableContent(tables, sheets, budget);
  const pivotSources = decodeDocumentPivotSources(value.pivotSources, sheets, tables, budget);
  const pivotTables = decodeDocumentPivots(value.pivotTables, sheets, pivotSources, budget, numericBackend);
  const sheetObjects = decodeDocumentObjects(value.sheetObjects, {sheets, tables, names: namedRanges,
    sources: pivotSources, pivots: pivotTables}, budget);
  validateDocumentSlicerFilters(sheetObjects, pivotTables, budget, numericBackend);
  const document: Immutable<AuthoredWorkbook> = ownData({...metadata,
    ...(value.colorTheme === undefined ? {} : {colorTheme: normalizeColorTheme(value.colorTheme)}),
    ...(value.defaultTextColor === undefined ? {} : {defaultTextColor: normalizeColorSpec(value.defaultTextColor)}), sheets, sheetOrder, namedRanges,
    tables, pivotSources, pivotTables, sheetObjects});
  return ownData({document, nextBorderOrder});
}

export function decodeDocumentAuthored(...args: Parameters<typeof planDecodeDocumentAuthored>) {
  const plan = planDecodeDocumentAuthored(...args);
  let step = plan.next(); while (!step.done) step = plan.next();
  return step.value;
}
