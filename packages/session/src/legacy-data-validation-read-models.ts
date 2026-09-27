import type {CellCoord} from "@msheet/core/types";
import type {DataValidationMessageCode} from "@msheet/workbook";
import type {DataValidationSourceError} from "@msheet/data-validation";

export interface SpreadsheetDataValidationFeedbackReadModel {
  kind: "warning" | "error";
  message: string;
  sheetId: string;
  coord: CellCoord;
  messageCode?: DataValidationMessageCode;
  sourceError?: DataValidationSourceError;
}

