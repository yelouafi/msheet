import type {EvaluationClock} from "@msheet/core/temporal";
import type {ColorSpec, ColorTheme} from "@msheet/core/colors";
import type { WorkbookIdentityCounters } from "./identity-counters";
import type { CellData } from "./cell";
import type { SheetObject } from "./chart";
import type { PivotRuleFormulas } from "./pivot-rule-formulas";
import type { NameFormulaBinding } from "./name-formula-binding";
import type { ConditionalFormatRule, DataValidationRule } from "@msheet/core/types";
import type { RuleFormulaBindingSlot } from "./rule-formula-binding";
import type { ReadIndex } from "../internal/read-index";
import type { CalculationDependencies } from "./calculation-dependencies";
import type { CellCoord, CellTextRun, CellSource, NamedRange, SpreadsheetTable, Worksheet, WorksheetFilter } from "@msheet/core/types";
import type { NormalizedPivotDefinition } from "@msheet/core/pivot-definition";
import type { PivotComputationOutput, PivotTabularLayout, ResolvedPivotSource } from "@msheet/pivot";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { CellStore } from "../internal/cell-store";
import type { StoredDomain, StoredValue } from "./value";
import type {StoredFormulaProgram} from "../internal/stored-program-root";
import type { GeneratedSheet } from "./generated-sheet";

/** Authored input is either a canonical formula or a literal with input metadata. */
export type CellContent =
  | { readonly kind: "formula"; readonly formula: string }
  | {
      readonly kind: "literal";
      readonly value: StoredValue;
      readonly input: string;
      readonly runs?: readonly CellTextRun[];
      readonly source?: Exclude<CellSource, { kind: "formula" }>;
    };

export interface AuthoredCell extends Omit<CellData, "input" | "value" | "source" | "spill" | "formulaHyperlinkTarget" | "richText"> {
  content: CellContent;
}

/** refersTo/baseCell describe the current definition for newly created callers.
 * Existing callers may retain earlier formula bases in their owned programs. */
export interface AuthoredName extends NamedRange {
  formulaBindings?: readonly NameFormulaBinding[];
}

export interface AuthoredRangeFilter extends WorksheetFilter {
  /** Absolute sheet rows excluded when this filter was last applied. */
  hiddenRows: Readonly<Record<number, true>>;
  hasHeaders: boolean;
  hasTotals: boolean;
}

/** Direct total-cell authorship survives rematerialization and hidden totals. */
export interface AuthoredTable extends Omit<SpreadsheetTable, "columns" | "filter"> {
  filter?: Omit<NonNullable<SpreadsheetTable["filter"]>, "hiddenRows"> & {hiddenRows: Readonly<Record<number, true>>};
  columns: (SpreadsheetTable["columns"][number] & {totalOverride?: CellContent})[];
}

/** Scoped formulas capture an explicit anchor, the first current measure cell,
 * or the report origin when initially empty. Refresh never rebases that anchor. */
export interface AuthoredConditionalFormatRule extends ConditionalFormatRule {
  pivotFormulas?: PivotRuleFormulas;
  formulaBindings?: readonly RuleFormulaBindingSlot[];
}

export interface AuthoredDataValidationRule extends DataValidationRule {
  formulaBindings?: readonly RuleFormulaBindingSlot[];
}

export interface AuthoredSheet extends Omit<Worksheet, "cells" | "filteredRows" | "gridRows" | "gridCols" | "filters" | "dataValidationRules" | "conditionalFormats"> {
  gridRows: number;
  gridCols: number;
  dataValidationRules?: AuthoredDataValidationRule[];
  conditionalFormats?: AuthoredConditionalFormatRule[];
  cells: CellStore<AuthoredCell>;
  filters?: Record<string, AuthoredRangeFilter>;
}

export type PivotSource =
  | import("@msheet/pivot").PivotRegionSource
  | { id: string; kind: "range"; revision: number; sheetId: string; range: { start: CellCoord; end: CellCoord }; fieldIds: readonly string[]; refreshPolicy: "manual" | "onSourceChange" }
  | { id: string; kind: "table"; revision: number; tableId: string; refreshPolicy: "manual" | "onSourceChange" };

export interface AuthoredPivot {
  id: string;
  name: string;
  sourceId: string;
  sheetId: string;
  anchor: CellCoord;
  definition: StoredDomain<NormalizedPivotDefinition>;
}

export interface WorkbookSettings {
  locale: string;
  functionLanguage: "" | "en" | "fr";
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
  workbookName: string | null;
}

/** Complete authored aggregate; storage formats remain host-selected adapters. */
export interface AuthoredWorkbook {
  sheets: Record<string, AuthoredSheet>;
  sheetOrder: readonly string[];
  namedRanges: Record<string, AuthoredName>;
  tables: Record<string, AuthoredTable>;
  pivotSources: Record<string, PivotSource>;
  pivotTables: Record<string, AuthoredPivot>;
  sheetObjects: Record<string, SheetObject>;
  defaultGrid: { rows: number; cols: number };
  settings: WorkbookSettings;
  customColors: readonly string[];
  colorTheme?: ColorTheme;
  defaultTextColor?: ColorSpec;
}

export interface FormulaEvaluationInput extends EvaluationClock {randomSeed: number}

export interface CalculatedCell {
  value: StoredValue;
  hyperlinkTarget?: string;
  spill?: CellData["spill"];
}

/** Effective grouping definition, result and layout share one source capture.
 * Retain the source for exact history and drill-through even when authored
 * source cells later change without refreshing a manually refreshed Pivot. */
export interface CalculatedPivot extends StoredDomain<PivotComputationOutput> {
  /** Exact authoring input and semantic locale used for this retained result. */
  definitionSnapshot: StoredDomain<NormalizedPivotDefinition>;
  locale: string;
  sourceRevision: number;
  resultRevision: number;
  sourceSnapshot: StoredDomain<ResolvedPivotSource<import("@msheet/pivot").PivotSource | import("@msheet/pivot").PivotRegionSource>>;
  layout: StoredDomain<PivotTabularLayout>;
}

/** Semantic results are installed with authored data and restored exactly. */
export interface WorkbookCalculation {
  /** Row visibility reflected by current calculated values; never persisted. */
  visibility: Record<string, Pick<AuthoredSheet, "hiddenRows" | "rowGroups"> & {readonly filteredRows: Readonly<Record<number, boolean>>; readonly filterMode: boolean}>;
  formulaEvaluations: Record<string, CellStore<FormulaEvaluationInput>>;
  tableDefinitions: Record<string, SpreadsheetTable>;
  cells: Record<string, CellStore<CalculatedCell>>;
  programs: Record<string, CellStore<StoredFormulaProgram>>;
  dependencies: Record<string, CellStore<CalculationDependencies>>;
  readIndex: ReadIndex;
  volatileFormulas: Record<string, CellStore<true>>;
  spillAnchors: Record<string, CellStore<{ readonly height: number; readonly width: number }>>;
  pivots: Record<string, CalculatedPivot>;
  generated: Record<string, GeneratedSheet>;
}

export interface WorkbookState {
  automaticRows?: readonly import("../row-height-resolver").WorkbookAutomaticRowHeight[];
  /** Captured command inputs for repeatable derived reads and exact history. */
  evaluation: FormulaEvaluationInput;
  document: AuthoredWorkbook;
  calculation: WorkbookCalculation;
  /** Allocator state is restored with history; failed preparation consumes none. */
  identities: WorkbookIdentityCounters;
}
