import {NATIVE_WORKBOOK_MAX_FILE_BYTES} from "@msheet/msheet-format";
import type {getUiStrings, UiMessageKey} from "./ui/ui-messages";

const errorLabels: Record<string, UiMessageKey> = {
  "invalid-file": "file.xlsx.openError.invalidFile", "empty-workbook": "file.xlsx.openError.emptyWorkbook",
  "invalid-compression": "file.openError.invalidCompression", "too-large": "file.openError.tooLarge",
  "invalid-json": "file.openError.invalidJson", "invalid-envelope": "file.openError.invalidEnvelope",
  "invalidDocument": "file.openError.invalidDocument",
  "pivotDependencyCycle": "file.openError.pivotDependencyCycle",
  "calculationLimit": "file.openError.calculationLimit",
  "invalid-document": "file.openError.invalidDocument", "unsupported-version": "file.openError.unsupportedVersion",
  "workbook-changed": "file.openError.changed", "file-too-large": "file.openError.tooLarge",
  "unsupported-file-type": "file.openError.unsupportedType",
};
/** Refused before reading: a dropped file or folder whose type Open does not accept. */
export const UNSUPPORTED_FILE_TYPE = {code: "unsupported-file-type"} as const;
/** Translate format and runtime refusal codes at the app boundary. */
export function workbookOpenErrorMessageKey(error: unknown, fallback: UiMessageKey = "file.openError.generic"): UiMessageKey {
  const code = error && typeof error === "object" && "code" in error && typeof error.code === "string" ? error.code : "";
  return Object.hasOwn(errorLabels, code) ? errorLabels[code] : fallback;
}

// Notice fragments omit the open-flow sentence and its suggested next step.
// Both presentations resolve the refusal code through errorLabels above.
const noticeReasons: Partial<Record<UiMessageKey, UiMessageKey>> = {
  "file.openError.invalidCompression": "recovery.reason.invalidCompression",
  "file.openError.invalidJson": "recovery.reason.invalidJson",
  "file.openError.invalidEnvelope": "recovery.reason.invalidEnvelope",
  "file.openError.invalidDocument": "recovery.reason.invalidDocument",
  "file.openError.unsupportedVersion": "recovery.reason.unsupportedVersion",
  "file.openError.changed": "recovery.reason.changed",
  "file.openError.tooLarge": "recovery.reason.tooLarge",
  "file.openError.pivotDependencyCycle": "recovery.reason.pivotDependencyCycle",
  "file.openError.calculationLimit": "recovery.reason.calculationLimit",
};
// Banner fragments follow a colon; standalone sentences keep their capitals.
const refusalReasons: Partial<Record<UiMessageKey, UiMessageKey>> = {
  "file.openError.invalidCompression": "file.openRefusalReason.invalidCompression",
  "file.openError.invalidJson": "file.openRefusalReason.invalidJson",
  "file.openError.invalidEnvelope": "file.openRefusalReason.invalidEnvelope",
  "file.openError.invalidDocument": "file.openRefusalReason.invalidDocument",
  "file.openError.unsupportedVersion": "file.openRefusalReason.unsupportedVersion",
  "file.openError.changed": "file.openRefusalReason.changed",
  "file.openError.tooLarge": "file.openRefusalReason.tooLarge",
  "file.openError.pivotDependencyCycle": "file.openRefusalReason.pivotDependencyCycle",
  "file.openError.calculationLimit": "file.openRefusalReason.calculationLimit",
  "file.openError.generic": "file.openRefusalReason.generic",
  "file.xlsx.openError.emptyWorkbook": "file.openRefusalReason.xlsx.emptyWorkbook",
  "file.xlsx.openError.invalidFile": "file.openRefusalReason.xlsx.invalidFile",
  "file.openError.unsupportedType": "file.openRefusalReason.unsupportedType",
};
const limitValues = {limit: NATIVE_WORKBOOK_MAX_FILE_BYTES / (1024 * 1024)};
type Translate = ReturnType<typeof getUiStrings>["t"];
export function workbookOpenErrorMessage(error: unknown, t: Translate, fallback?: UiMessageKey): string {
  return t(workbookOpenErrorMessageKey(error, fallback), limitValues);
}
export function workbookNoticeReason(error: unknown, t: Translate): string {
  return t(noticeReasons[workbookOpenErrorMessageKey(error)] ?? "recovery.reason.generic", limitValues);
}

export function workbookOpenRefusalReason(error: unknown, t: Translate): string {
  return t(refusalReasons[workbookOpenErrorMessageKey(error)] ?? "file.openRefusalReason.generic", limitValues);
}
