import type {
  DataValidationMessageCode,
  DataValidationSourceError,
  DataValidationSourceErrorCode,
} from "./spreadsheet-ui-session";
import type { UiMessageKey } from "./ui-messages";

type Translate = (key: UiMessageKey) => string;

export function getDataValidationMessage(
  message: string,
  t: Translate,
  messageCode?: DataValidationMessageCode | null,
): string {
  if (messageCode === "booleanError") return t("dataValidation.booleanError");
  if (messageCode === "booleanWarning") return t("dataValidation.booleanWarning");
  if (messageCode === "wholeNumberError") return t("dataValidation.wholeNumberError");
  if (messageCode === "wholeNumberWarning") return t("dataValidation.wholeNumberWarning");
  if (messageCode === "decimalError") return t("dataValidation.decimalError");
  if (messageCode === "decimalWarning") return t("dataValidation.decimalWarning");
  if (messageCode === "dateError") return t("dataValidation.dateError");
  if (messageCode === "dateWarning") return t("dataValidation.dateWarning");
  if (messageCode === "timeError") return t("dataValidation.timeError");
  if (messageCode === "timeWarning") return t("dataValidation.timeWarning");
  if (messageCode === "textLengthError") return t("dataValidation.textLengthError");
  if (messageCode === "textLengthWarning") return t("dataValidation.textLengthWarning");
  if (messageCode === "customFormulaError") return t("dataValidation.customFormulaError");
  if (messageCode === "customFormulaWarning") return t("dataValidation.customFormulaWarning");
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
