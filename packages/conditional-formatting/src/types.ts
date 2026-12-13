import type {EvaluationClock} from "@msheet/core/temporal";
import type {ResolvedValueConversion} from "@msheet/formula/coercion";
import type { DeepReadonly } from "@msheet/core/readonly";
import type {
  ConcreteCellFormat,
  CellData,
  CellCoord,
  CellRange,
  ConditionalFormatRule,
  NamedRange,
  Worksheet,
} from "@msheet/core/types";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";
import type { StructuredReferenceNode } from "@msheet/formula/ast";
import type { SpreadsheetError } from "@msheet/core/errors";
import type { FormulaEvaluationResources } from "@msheet/formula/eval-context";

export interface ConditionalFormatRuleInput {
  id?: string;
  ranges: ConditionalFormatRule["ranges"];
  formulaAnchor?: ConditionalFormatRule["formulaAnchor"];
  priority?: number;
  stopIfTrue?: boolean;
  scope?: ConditionalFormatRule["scope"];
  condition: ConditionalFormatRule["condition"];
  format: Partial<ConcreteCellFormat>;
}

export interface ConditionalFormatEvaluationOptions {
  resources?: FormulaEvaluationResources;
  /** Resolve a named expression for this caller. Returned text is already
   * instantiated. Keep resolver identity specific to one formula snapshot. */
  resolveNameFormula?: (name: DeepReadonly<NamedRange>, owner: {readonly sheetId: string; readonly cell: Readonly<CellCoord>}) => string | undefined;
  /** Resolve one formula at its destination cell from an immutable snapshot.
   * Returned text is already instantiated; undefined uses the rule template.
   * The evaluation kind distinguishes generated-cell membership from a rule-wide
   * threshold, whose anchor may lie outside coverage. An object result supplies
   * the resolved evaluation coordinate; per-cell results must keep their caller.
   * A resolver identity must not be reused for different binding state. */
  resolveFormula?: (owner: {readonly sheetId: string; readonly ruleId: string;
    readonly cell: Readonly<CellCoord>; readonly formula: string;
    readonly evaluation: "cell" | "ruleThreshold"}) => string | {
      readonly formula: string; readonly cell: Readonly<CellCoord>;
    } | undefined;
  /** Read-only cells from one immutable evaluation snapshot. A reader's
   * identity must not be reused for a different snapshot. Missing cells are
   * authoritative and never fall back to the legacy worksheet cell map. */
  getCellData?: (sheetId: string, row: number, col: number) => DeepReadonly<CellData> | undefined;
  /** Resolve table geometry only; cell values still use the snapshot reader. */
  resolveTableReference?: (reference: DeepReadonly<StructuredReferenceNode>, owner: {readonly sheetId: string; readonly cell: CellCoord}) =>
    {readonly sheetId: string; readonly range: DeepReadonly<CellRange>} | SpreadsheetError | undefined;
  /** Reserve a rectangular formula range before allocating or reading it.
   * Does not cover arrays allocated internally by formula functions. */
  reserveFormulaRange?: (height: number, width: number) => void;
  /** Filter-mode query for any referenced worksheet ID. */
  isSheetFilterMode?: (sheetId: string) => boolean;
  /** The last row of a range a host cannot read cell by cell (A:A) that can hold a value;
   * every row below it is blank. The host charges the rows it stands for. */
  rangeExtent?: (sheetId: string, top: number, left: number, bottom: number, right: number) => number;
  /** Reserve statistical working sets before scanning any covered cells.
   * Invoked only when the snapshot's rule statistics are not cached. */
  reserveStatistics?: (ranges: readonly DeepReadonly<CellRange>[]) => void;
  sheets?: DeepReadonly<Record<string, Worksheet>>;
  sheetOrder?: readonly string[];
  namedRanges?: DeepReadonly<Record<string, NamedRange>>;
  cache?: ConditionalFormatEvaluationCache;
  /** Starts recording what the host charges while a statistic is built; the returned function stops recording and
   * returns a function that charges the same again. A cached statistic replays it, so what a read costs never depends
   * on which read built the statistic. */
  recordCharges?: () => () => () => void;
  conversion: ResolvedValueConversion;
  clock: EvaluationClock;
  /** Host-owned stream per formula evaluation. Stable owner coordinates let a
   * snapshot host replay entropy independently of cell/rule traversal order. */
  createRandomSource?: (owner: {readonly sheetId: string; readonly cell: Readonly<CellCoord>;
    readonly ruleId: string; readonly expression: string}) => () => number;
  functionRegistry?: FormulaFunctionRegistryReadView;
  workbookName?: string;
}

export interface ConditionalFormatEvaluationCache {
  duplicateValueCounts: WeakMap<ConditionalFormatRule, Map<string, number>>;
  colorScaleStats: WeakMap<ConditionalFormatRule, ConditionalFormatColorScaleStats | null>;
  dataBarStats: WeakMap<ConditionalFormatRule, ConditionalFormatDataBarStats | null>;
  iconSetStats: WeakMap<ConditionalFormatRule, ConditionalFormatIconSetStats | null>;
  rankedValueCutoffs: WeakMap<ConditionalFormatRule, number | null>;
  averageValues: WeakMap<ConditionalFormatRule, number | null>;
  /** What building the statistic of a rule charged, to charge again when it is reused. */
  replays: WeakMap<ConditionalFormatRule, () => void>;
}

export interface ConditionalFormatNormalizationOptions {
  functionRegistry?: FormulaFunctionRegistryReadView;
}

export interface ConditionalFormatColorScaleStats {
  min: number;
  mid: number;
  max: number;
}

export interface ConditionalFormatDataBarStats {
  min: number;
  max: number;
  axisRatio: number;
}

export interface ConditionalFormatIconSetStats {
  low: number;
  high: number;
}
