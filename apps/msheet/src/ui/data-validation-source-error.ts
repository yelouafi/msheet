import type {
  DataValidationSourceError,
  DataValidationSourceErrorCode,
} from "./spreadsheet-ui-session";
import type { UiMessageKey } from "./ui-messages";

type Translate = (key: UiMessageKey) => string;

export function getDataValidationSourceErrorMessage(
  error: DataValidationSourceError,
  t: Translate,
): string {
  const keyByCode: Record<DataValidationSourceErrorCode, UiMessageKey> = {
    missingSheet: "dataValidation.sourceError.missingSheet",
    missingNamedRange: "dataValidation.sourceError.missingNamedRange",
    invalidRange: "dataValidation.sourceError.invalidRange",
    deletedRange: "dataValidation.sourceError.deletedRange",
    empty: "dataValidation.sourceError.empty",
    unresolved: "dataValidation.sourceError.unresolved",
  };
  return t(keyByCode[error.code]);
}
