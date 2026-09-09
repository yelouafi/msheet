import type {WorkbookFileDiagnostic} from "../workbook-file-formats";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
export interface WorkbookFileNotice {
  readonly fileName: string;
  readonly operation: "open" | "save";
  readonly diagnostics: readonly WorkbookFileDiagnostic[];
}
export function WorkbookFileWarnings({notice, displayLanguage}: {notice?: WorkbookFileNotice; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage);
  const warnings = notice?.diagnostics.filter(item => item.code !== "legacy-native-migrated") ?? [];
  if (!notice || !warnings.length) return null;
  const detail = t("file.xlsx.compatibilityWarningDetail", {name: notice.fileName, count: warnings.length});
  return <details role="note" data-testid="workbook-file-warnings" className="max-h-40 shrink-0 overflow-auto px-3 py-1 text-sm text-amber-900">
    <summary>{t(notice.operation === "open" ? "feedback.xlsxOpenedWithWarnings" : "feedback.xlsxSavedWithWarnings", {detail})}</summary>
    <ul className="list-disc pl-5">{warnings.map((warning, index) => <li key={`${warning.code}-${index}`}>{warning.sheetName ? `${warning.sheetName}: ` : ""}{warning.message}</li>)}</ul>
  </details>;
}
