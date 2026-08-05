import type {
  DataValidationSourceError,
  DataValidationSourceErrorCode,
} from "./spreadsheet-ui-session";
import type { UiMessageKey } from "./ui-i18n";

type Translate = (key: UiMessageKey) => string;

export function getDataValidationMessage(message: string, t: Translate): string {
  if (message === "Enter TRUE or FALSE.") return t("dataValidation.booleanError");
  if (message === "This value is not TRUE or FALSE.") return t("dataValidation.booleanWarning");
  return message;
}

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
