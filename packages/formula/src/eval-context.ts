import type { CellValue } from "@msheet/core/types";
import type { NumericBackend } from "@msheet/core/numeric";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { StructuredReferenceNode } from "./ast";
import type { ASTNode } from "./ast";
import type { FormulaFunctionRegistryReadView } from "./function-registry";
import type { FormulaResult } from "./reference-value";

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

export interface EvalContext {
  getCellValue(sheet: string, row: number, col: number): CellValue;
  getRangeValues(
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): CellValue[][];
  getCellInput?(sheet: string, row: number, col: number): string | null;
  resolvePivotData?(request: FormulaPivotDataRequest): CellValue;
  isRowFiltered?(sheet: string, row: number): boolean;
  isRowManuallyHidden?(sheet: string, row: number): boolean;
  currentSheet: string;
  currentCell?: {
    row: number;
    col: number;
  };
  numeric: NumericBackend;
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  now?: Date;
  names?: Record<string, FormulaResult>;
  resolveDefinedName?: (name: string, qualifier?: string) => FormulaResult | undefined;
  resolveDefinedNameExpression?: (
    name: string,
    qualifier?: string,
  ) => { node: ASTNode; currentSheet?: string; currentCell?: { row: number; col: number } } | undefined;
  resolveStructuredReference?: (reference: StructuredReferenceNode) => FormulaResult | undefined;
  functionRegistry?: FormulaFunctionRegistryReadView;
}
