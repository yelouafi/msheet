import type {
  CellCoord,
  DataValidationComparisonOperator,
  DataValidationMessage,
  DataValidationRule,
  DataValidationInvalidBehavior,
  DataValidationListSource,
  DataValidationNumericMode,
  SelectionRange,
} from "@msheet/core/types";
import type {DataValidationSourceError} from "@msheet/data-validation";

/** Semantic command and selection contracts shared by validation editors. */
export type DataValidationCommand =
  | {
      kind: "applyListRule";
      ranges?: SelectionRange[];
      source?: DataValidationListSource;
      /** Legacy literal-list command shape. */
      values?: string[];
      invalidBehavior?: DataValidationInvalidBehavior;
      allowBlank?: boolean;
      inputMessage?: DataValidationMessage;
      errorMessage?: DataValidationMessage;
    }
  | {
      kind: "clearSelectedRules";
    }
  | {
      kind: "applyCheckboxRule";
      ranges?: SelectionRange[];
      invalidBehavior?: DataValidationInvalidBehavior;
      allowBlank?: boolean;
      inputMessage?: DataValidationMessage;
      errorMessage?: DataValidationMessage;
    }
  | {
      kind: "applyNumericRule";
      ranges?: SelectionRange[];
      mode: DataValidationNumericMode;
      operator: DataValidationComparisonOperator;
      operand: number | string;
      operand2?: number | string;
      invalidBehavior?: DataValidationInvalidBehavior;
      allowBlank?: boolean;
      inputMessage?: DataValidationMessage;
      errorMessage?: DataValidationMessage;
    }
  | {
      kind: "applyCustomFormulaRule";
      ranges?: SelectionRange[];
      formula: string;
      invalidBehavior?: DataValidationInvalidBehavior;
      allowBlank?: boolean;
      inputMessage?: DataValidationMessage;
      errorMessage?: DataValidationMessage;
    }
  | {
      kind: "toggleCheckbox";
      sheetId: string;
      coord: CellCoord;
    }
  | {
      kind: "selectListValue";
      sheetId: string;
      coord: CellCoord;
      value: string;
    };

export interface DataValidationSelectionReadModel {
  activeCell: CellCoord;
  activeSheetId: string;
  activeRule: DataValidationRule | null;
  rules: DataValidationRule[];
  selectionRangeText: string;
  selectionRanges: SelectionRange[];
  sourceSheets: Array<{ id: string; name: string }>;
  namedRangeNames: string[];
  numericOperandText?: string;
  numericOperand2Text?: string;
  customFormulaText?: string;
  sourceError?: DataValidationSourceError;
}

