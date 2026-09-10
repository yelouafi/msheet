import type {CellCoord, NamedRange, SheetObject, SpreadsheetTable, Worksheet} from "@msheet/core/types";
import type {DateOrderPreference} from "@msheet/core/temporal";
import type {FormulaLanguageSetting} from "@msheet/formula/formula-locale";
import type {PersistedPivotDefinitionV6, PivotSource} from "@msheet/pivot";

/** Historical Pivot payload stored by native v0/v1 documents. */
export interface NativeWorkbookPivotTableV6 {
  id: string;
  name: string;
  sourceId: string;
  sheetId: string;
  anchor: CellCoord;
  definition: PersistedPivotDefinitionV6;
  resultRevision: number;
}

/** Compatibility schema for native v0/v1 envelopes, independent of the legacy
 * engine API. This is not the current runtime's format-neutral WorkbookDocument.
 * Keep this readable while migrating historical files to the current schema. */
export interface NativeWorkbookDocumentV1 {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  config?: {rows?: number; cols?: number};
  namedRanges?: Record<string, NamedRange>;
  tables?: Record<string, SpreadsheetTable>;
  pivotSources?: Record<string, PivotSource>;
  pivotTables?: Record<string, NativeWorkbookPivotTableV6>;
  sheetObjects?: Record<string, SheetObject>;
  locale?: string;
  functionLanguage?: FormulaLanguageSetting;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  currencySymbol?: string;
  customColors?: string[];
}
