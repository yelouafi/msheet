import type { DataValidationInvalidBehavior, DataValidationMessage } from "@msheet/core/types";
import type { Immutable } from "./internal/owned-data";
import type { ValidationSourceError } from "./features/data-validation-check";

/** Transient command feedback; never retained in workbook state or history. */
export interface WorkbookValidationIssue {
  readonly sheetId: string;
  readonly row: number;
  readonly col: number;
  readonly ruleId: string;
  readonly behavior: DataValidationInvalidBehavior;
  readonly message?: Immutable<DataValidationMessage>;
  readonly sourceError?: ValidationSourceError;
}
export interface ValidationFeedback {readonly validation?: readonly WorkbookValidationIssue[]}
