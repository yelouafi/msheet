import type {UiMessageKey} from "./ui/ui-messages";

const errorLabels: Record<string, UiMessageKey> = {
  "invalid-file": "file.xlsx.openError.invalidFile", "empty-workbook": "file.xlsx.openError.emptyWorkbook",
  "invalid-compression": "file.openError.invalidCompression", "too-large": "file.openError.tooLarge",
  "invalid-json": "file.openError.invalidJson", "invalid-envelope": "file.openError.invalidEnvelope",
  "invalidDocument": "file.openError.invalidDocument",
  "filterCalculationDidNotSettle": "file.openError.filterCalculationDidNotSettle",
  "pivotDependencyCycle": "file.openError.pivotDependencyCycle",
  "calculationLimit": "file.openError.calculationLimit",
  "invalid-document": "file.openError.invalidDocument", "unsupported-version": "file.openError.unsupportedVersion",
  "workbook-changed": "file.openError.changed", "file-too-large": "file.openError.tooLarge",
};
/** Translate format and runtime refusal codes at the app boundary. */
export function workbookOpenErrorMessageKey(error: unknown, fallback: UiMessageKey = "file.openError.generic"): UiMessageKey {
  const code = error && typeof error === "object" && "code" in error && typeof error.code === "string" ? error.code : "";
  return Object.hasOwn(errorLabels, code) ? errorLabels[code] : fallback;
}
