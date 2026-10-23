import type {WorkbookFileDiagnostic} from "../workbook-file-formats";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {MessageBanner} from "./WorkbookMessageBanner";
export interface WorkbookFileNotice {
  readonly fileName: string;
  readonly operation: "open" | "save";
  readonly diagnostics: readonly WorkbookFileDiagnostic[];
}
/** Whether a file notice has loss diagnostics to show (a clean open or save shows nothing). */
export const hasWorkbookFileWarnings = (notice?: WorkbookFileNotice): notice is WorkbookFileNotice => !!notice?.diagnostics.length;

/** XLSX loss diagnostics as a message-area row; it stays until dismissed. */
export function WorkbookFileWarnings({notice, displayLanguage, onDismiss}: {notice?: WorkbookFileNotice; displayLanguage?: DisplayLanguageSetting; onDismiss?: () => void}) {
  const {t} = getUiStrings(displayLanguage);
  if (!hasWorkbookFileWarnings(notice)) return null;
  const warnings = notice.diagnostics;
  const detail = t("file.xlsx.compatibilityWarningDetail", {name: notice.fileName, count: warnings.length});
  return <MessageBanner tone="warning" role="note" testId="workbook-file-warnings" onDismiss={onDismiss} dismissLabel={t("feedback.dismiss")}>
    <details className="max-h-40 overflow-auto">
      <summary>{t(notice.operation === "open" ? "feedback.xlsxOpenedWithWarnings" : "feedback.xlsxSavedWithWarnings", {detail})}</summary>
      <ul className="list-disc pl-5">{warnings.map((warning, index) => <li key={`${warning.code}-${index}`}>{warning.sheetName ? `${warning.sheetName}: ` : ""}{warning.message}</li>)}</ul>
    </details>
  </MessageBanner>;
}
