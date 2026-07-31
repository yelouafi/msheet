import type {
  SpreadsheetPivotTableCommandErrorCode,
  SpreadsheetPivotTableFieldCommandErrorCode,
} from "./spreadsheet-ui-session";
import type { useUiStrings } from "./ui-i18n";

export function getPivotTableCommandErrorMessage(
  code:
    | SpreadsheetPivotTableCommandErrorCode
    | SpreadsheetPivotTableFieldCommandErrorCode,
  t: ReturnType<typeof useUiStrings>["t"],
): string {
  switch (code) {
    case "minimumMeasure":
      return t("pivotTable.error.minimumMeasure");
    case "duplicatePlacement":
      return t("pivotTable.error.duplicatePlacement");
    case "invalidCaption":
      return t("pivotTable.error.invalidCaption");
    case "duplicateCaption":
      return t("pivotTable.error.duplicateCaption");
    case "invalidLabelFilter":
      return t("pivotTable.error.invalidLabelFilter");
    case "invalidValueFilter":
      return t("pivotTable.error.invalidValueFilter");
    case "invalidRankFilter":
      return t("pivotTable.error.invalidRankFilter");
    case "invalidSubtotal":
      return t("pivotTable.error.invalidSubtotal");
    case "invalidDateGrouping":
      return t("pivotTable.error.invalidDateGrouping");
    case "invalidNumericGrouping":
      return t("pivotTable.error.invalidNumericGrouping");
    case "invalidGrouping":
      return t("pivotTable.error.invalidManualGrouping");
    case "refreshFailed":
      return t("pivotTable.error.refreshFailed");
    case "invalidDestination":
      return t("pivotTable.error.invalidDestination");
    case "moveFailed":
      return t("pivotTable.error.moveFailed");
    case "duplicateFailed":
      return t("pivotTable.error.duplicateFailed");
    case "invalidSource":
      return t("pivotTable.error.invalidChangeSource");
    case "changeSourceFailed":
      return t("pivotTable.error.changeSourceFailed");
    case "deleteFailed":
      return t("pivotTable.error.deleteFailed");
    default:
      return t("pivotTable.error.fieldUpdateFailed");
  }
}
