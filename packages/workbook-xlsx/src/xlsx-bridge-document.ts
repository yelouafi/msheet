import type {XlsxCoreUnsupportedFilterKind} from "@msheet/xlsx";
import type {ColorSpec, ColorTheme} from "@msheet/core/colors";
import type {CellCoord, NamedRange, SheetObject, SpreadsheetTable, Worksheet} from "@msheet/core/types";
import type {DateOrderPreference} from "@msheet/core/temporal";
import type {FormulaLanguageSetting} from "@msheet/formula/formula-locale";
import type {PersistedPivotDefinitionV6, PivotSource} from "@msheet/pivot";

export type XlsxFilterLossKind = XlsxCoreUnsupportedFilterKind | "missingDxf" | "unsupportedWildcard" | "nonFiniteThreshold" | "unmatchedValue" | "unsupportedComparison" | "unverifiedValue" | "epochFormula" | "roundedValue" | "unmatchedColor" | "dateValueOverlap" | "unmatchedDateGroup" | "unverifiedDateGroup";

/** Import-only filter losses, shared by attribution and consequence diagnostics. */
export interface XlsxFilterLoss {
  readonly lossyColumns: ReadonlySet<number>;
  readonly descriptions: readonly {readonly col: number; readonly kinds: readonly XlsxFilterLossKind[]}[];
}
export type XlsxBridgeWorksheet = Worksheet & {filterLoss?: XlsxFilterLoss};
export type XlsxBridgeTable = SpreadsheetTable & {filterLoss?: XlsxFilterLoss};

/** Pivot data exchanged by the compatibility XLSX feature codec. */
export interface XlsxBridgePivotTableV6 {
  id: string;
  name: string;
  sourceId: string;
  sheetId: string;
  anchor: CellCoord;
  definition: PersistedPivotDefinitionV6;
  resultRevision: number;
}

/** Data exchanged by the established XLSX feature codec and compatibility adapter.
 * Structurally preserves the historical adapter API without depending on its
 * engine. The runtime adapter maps this intermediate data to authored/results
 * documents; this is neither the standalone XLSX model nor a native file schema.
 */
export interface XlsxBridgeDocument {
  sheets: Record<string, XlsxBridgeWorksheet>;
  sheetOrder: string[];
  config?: {rows?: number; cols?: number};
  namedRanges?: Record<string, NamedRange>;
  tables?: Record<string, XlsxBridgeTable>;
  pivotSources?: Record<string, PivotSource>;
  pivotTables?: Record<string, XlsxBridgePivotTableV6>;
  sheetObjects?: Record<string, SheetObject>;
  locale?: string;
  functionLanguage?: FormulaLanguageSetting;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  currencySymbol?: string;
  customColors?: string[];
  colorTheme?: ColorTheme;
  defaultTextColor?: ColorSpec;
}
