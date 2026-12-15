import type {WorkbookFileDiagnostic} from "../workbook-file-formats";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {MessageBanner} from "./WorkbookMessageBanner";
import {ChevronRightIcon} from "./icons";
export interface WorkbookFileNotice {
  readonly fileName: string;
  /** "cancel": the user cancelled opening the file; the workbook is unchanged. */
  readonly operation: "open" | "save" | "cancel";
  readonly diagnostics: readonly WorkbookFileDiagnostic[];
}
/** Whether a file notice has loss diagnostics to show (a clean open or save shows nothing). */
export const hasWorkbookFileWarnings = (notice?: WorkbookFileNotice): notice is WorkbookFileNotice => !!notice?.diagnostics.length;

/** XLSX loss diagnostics as a message-area row; it stays until dismissed. */
export function WorkbookFileWarnings({notice, displayLanguage, onDismiss}: {notice?: WorkbookFileNotice; displayLanguage?: DisplayLanguageSetting; onDismiss?: () => void}) {
  const {t, language} = getUiStrings(displayLanguage);
  if (!hasWorkbookFileWarnings(notice)) return null;
  const warnings = notice.diagnostics;
  const one = new Intl.PluralRules(language).select(warnings.length) === "one";
  const detail = t(one ? "file.xlsx.compatibilityWarningDetailOne" : "file.xlsx.compatibilityWarningDetail", {name: notice.fileName, count: warnings.length});
  return <MessageBanner tone="warning" role="note" testId="workbook-file-warnings" onDismiss={onDismiss} dismissLabel={t("feedback.dismiss")}>
    <details className="group max-h-40 overflow-auto">
      {/* The kit chevron replaces the browser's disclosure triangle; it turns down while the list is open. */}
      <summary className="flex cursor-pointer list-none items-center gap-1 [&::-webkit-details-marker]:hidden">
        <span aria-hidden="true" className="inline-flex shrink-0 transition-transform group-open:rotate-90"><ChevronRightIcon /></span>
        {t(notice.operation === "open" ? "feedback.xlsxOpenedWithWarnings" : "feedback.xlsxSavedWithWarnings", {detail})}
      </summary>
      <ul className="list-disc pl-5">{warnings.map((warning, index) => <li key={`${warning.code}-${index}`}>{warning.sheetName ? `${warning.sheetName}: ` : ""}{warning.message}</li>)}</ul>
    </details>
  </MessageBanner>;
}
