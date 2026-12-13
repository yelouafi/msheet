import type {EvaluationClock} from "@msheet/core/temporal";
import type { CellValue } from "@msheet/core/types";
import type { NumericBackend } from "@msheet/core/numeric";
import type {ResolvedValueConversion} from "./coercion";
import type { StructuredReferenceNode } from "./ast";
import type { ASTNode } from "./ast";
import type { FormulaFunctionRegistryReadView } from "./function-registry";
import type { FormulaEvaluationResult, FormulaResult } from "./reference-value";

export interface FormulaPivotDataItem {
  field: string;
  item: CellValue;
}

export interface FormulaPivotDataRequest {
  dataField: string;
  pivotTable: {
    sheet: string;
    row: number;
    col: number;
  };
  items: readonly FormulaPivotDataItem[];
}

export interface FormulaEvaluationResources {
  step?(): void;
  reserveArray?(height: number, width: number): void;
  /** Rows that repeat one computed row (a whole column's blank tail), charged but never allocated.
   * Absent: operators build such arrays cell by cell and read ranges eagerly. */
  reserveTail?(rows: number, width: number): void;
}

export interface EvalContext {
  /** Host-owned execution accounting; no workbook mutation authority. */
  resources?: FormulaEvaluationResources;
  getCellValue(sheet: string, row: number, col: number): CellValue;
  getRangeValues(
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): CellValue[][];
  /** Last row (at least startRow - 1) that can hold a value: every cell below it in the
   * rectangle is blank. The whole rectangle counts as read. Absent: no rows are skipped. */
  getRangeExtent?(sheet: string, startRow: number, startCol: number, endRow: number, endCol: number): number;
  /** Resolve a formula anchor to its current spill (or singleton) reference. */
  resolveSpillReference?(sheet: string, row: number, col: number, referenceIntent?: boolean): FormulaResult;
  getCellInput?(sheet: string, row: number, col: number): string | null;
  resolvePivotData?(request: FormulaPivotDataRequest): CellValue;
  /** Active criteria on the referenced sheet, independent of the snapshot row union. */
  isSheetFilterMode?(sheet: string): boolean;
  isRowFiltered?(sheet: string, row: number): boolean;
  isRowManuallyHidden?(sheet: string, row: number): boolean;
  currentSheet: string;
  currentCell?: {
    row: number;
    col: number;
  };
  numeric: NumericBackend;
  conversion: ResolvedValueConversion;
  clock: EvaluationClock;
  /** Evaluation-owned entropy, returning a finite value in [0, 1). Hosts can
   * supply a captured/replayable stream. Omission uses Math.random. */
  random?: () => number;
  names?: Record<string, FormulaResult>;
  resultNames?: Record<string, FormulaEvaluationResult>;
  resolveDefinedName?: (name: string, qualifier?: string, referenceResult?: boolean) => FormulaResult | undefined;
  resolveDefinedNameExpression?: (
    name: string,
    qualifier?: string,
  ) => { node: ASTNode; currentSheet?: string; currentCell?: { row: number; col: number }; context?: EvalContext } | undefined;
  resolveStructuredReference?: (reference: StructuredReferenceNode, referenceIntent?: boolean) => FormulaResult | undefined;
  functionRegistry?: FormulaFunctionRegistryReadView;
}
