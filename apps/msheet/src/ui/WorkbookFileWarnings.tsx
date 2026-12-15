import type {WorkbookFileDiagnostic} from "../workbook-file-formats";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {MessageBanner} from "./WorkbookMessageBanner";
import {ChevronRightIcon} from "./icons";
export interface WorkbookFileNotice {
  readonly fileName: string;
  readonly replacementRemovalFailed?: boolean;
  /**
   * "cancel": the user cancelled opening the file; the workbook is unchanged. "copy": Make a copy switched to the new
   * browser copy named `fileName`. "switch": opening `fileName` chose its copy already saved in this browser.
   * "restore": a version-history snapshot was restored; `fileName` is its time as Version history showed it.
   */
  readonly operation: "open" | "save" | "cancel" | "copy" | "switch" | "restore";
  readonly diagnostics: readonly WorkbookFileDiagnostic[];
  /** An open or switch for the first of several dropped files: how many were dropped. */
  readonly droppedFiles?: number;
  /**
   * A switch could not link its saved copy to the reopened file: `target` names the file Save still writes (null: the
   * workbook is not linked to any).
   */
  readonly relinkFailed?: {readonly target: string | null};
}
/**
 * What a drop of several files says about the one it used: "Opened “name”." (a workbook open or a switch to its saved
 * copy) or "“name” is ready to import." (the CSV/TSV preview), then how many other dropped files were not opened.
 */
export function droppedFilesMessage(t: ReturnType<typeof getUiStrings>["t"], language: string, kind: "opened" | "ready", name: string, dropped: number) {
  const skipped = dropped - 1, one = new Intl.PluralRules(language).select(skipped) === "one";
  return t(kind === "opened" ? one ? "fileDrop.openedOne" : "fileDrop.openedMany" : one ? "fileDrop.readyOne" : "fileDrop.readyMany", {name, skipped});
}
/** Whether a file notice has loss diagnostics to show (a clean open or save shows nothing). */
export const hasWorkbookFileWarnings = (notice?: WorkbookFileNotice): notice is WorkbookFileNotice => !!notice?.diagnostics.length;

/**
 * XLSX loss diagnostics as a message-area row; it stays until dismissed. An opened file's row starts with the
 * browser-copy notice, and for the first of several dropped files says so (one row: a separate information row would
 * expire behind this warning).
 */
export function WorkbookFileWarnings({notice, displayLanguage, onDismiss}: {notice?: WorkbookFileNotice; displayLanguage?: DisplayLanguageSetting; onDismiss?: () => void}) {
  const {t, language} = getUiStrings(displayLanguage);
  if (!hasWorkbookFileWarnings(notice)) return null;
  const warnings = notice.diagnostics;
  const one = new Intl.PluralRules(language).select(warnings.length) === "one";
  // An opened file's row names the file in its first line; the summary then gives only the count.
  const opened = notice.operation === "open", dropped = notice.droppedFiles ?? 0;
  const summary = opened ? t(one ? "file.xlsx.compatibilityWarningCountOne" : "file.xlsx.compatibilityWarningCount", {count: warnings.length})
    : t("feedback.xlsxSavedWithWarnings", {detail: t(one ? "file.xlsx.compatibilityWarningDetailOne" : "file.xlsx.compatibilityWarningDetail", {name: notice.fileName, count: warnings.length})});
  return <MessageBanner tone="warning" role="note" testId="workbook-file-warnings" onDismiss={onDismiss} dismissLabel={t("feedback.dismiss")}>
    {opened ? <p data-testid="workbook-file-copy-notice">{t("feedback.openedBrowserCopy", {name: notice.fileName})}</p> : null}
    {opened && dropped > 1 ? <p data-testid="workbook-drop-info">{droppedFilesMessage(t, language, "opened", notice.fileName, dropped)}</p> : null}
    <details className="group max-h-40 overflow-auto">
      {/* The kit chevron replaces the browser's disclosure triangle; it turns down while the list is open. */}
      <summary className="flex cursor-pointer list-none items-center gap-1 [&::-webkit-details-marker]:hidden">
        <span aria-hidden="true" className="inline-flex shrink-0 transition-transform group-open:rotate-90"><ChevronRightIcon /></span>
        {summary}
      </summary>
      <ul className="list-disc pl-5">{warnings.map((warning, index) => <li key={`${warning.code}-${index}`}>{warning.sheetName ? `${warning.sheetName}: ` : ""}{warning.message}</li>)}</ul>
    </details>
  </MessageBanner>;
}
