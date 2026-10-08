import type { DataValidationCondition, DataValidationNumericMode, DataValidationInvalidBehavior, DataValidationMessage } from "@msheet/core/types";
import type { Immutable } from "./internal/owned-data";
import type { ValidationSourceError } from "./features/data-validation-check";

/** Transient command feedback; never retained in workbook state or history. */
export interface WorkbookValidationIssue {
  readonly sheetId: string;
  readonly row: number;
  readonly col: number;
  readonly ruleId: string;
  readonly constraint: Exclude<DataValidationCondition["kind"], "number"> | DataValidationNumericMode;
  readonly behavior: DataValidationInvalidBehavior;
  readonly message?: Immutable<DataValidationMessage>;
  readonly sourceError?: ValidationSourceError;
  /** Choices resolved against the proposed transaction, including rejected edits. */
  readonly allowedValues?: readonly string[];
}
export interface ValidationFeedback {readonly validation?: readonly WorkbookValidationIssue[]}
