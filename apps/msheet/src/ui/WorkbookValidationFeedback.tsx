import {CloseIcon} from "./icons";
import {useEffect, useSyncExternalStore} from "react";
import type {WorkbookSession, WorkbookValidationFeedbackReadModel} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import {getDataValidationSourceErrorMessage} from "./data-validation-source-error";

const messages = {
  list: {error: "dataValidation.listError", warning: "dataValidation.listWarning"},
  boolean: {error: "dataValidation.booleanError", warning: "dataValidation.booleanWarning"},
  customFormula: {error: "dataValidation.customFormulaError", warning: "dataValidation.customFormulaWarning"},
  wholeNumber: {error: "dataValidation.wholeNumberError", warning: "dataValidation.wholeNumberWarning"},
  decimal: {error: "dataValidation.decimalError", warning: "dataValidation.decimalWarning"},
  date: {error: "dataValidation.dateError", warning: "dataValidation.dateWarning"},
  time: {error: "dataValidation.timeError", warning: "dataValidation.timeWarning"},
  textLength: {error: "dataValidation.textLengthError", warning: "dataValidation.textLengthWarning"},
} as const satisfies Record<WorkbookValidationFeedbackReadModel["issue"]["constraint"], Record<"error" | "warning", UiMessageKey>>;

export function WorkbookValidationFeedback({session, displayLanguage}: {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting}) {
  const feedback = useSyncExternalStore(session.subscribe, session.snapshot).validationFeedback, {t} = getUiStrings(displayLanguage);
  useEffect(() => {
    if (!feedback) return;
    const timeout = window.setTimeout(() => session.clearValidationFeedback(feedback.id), 5200);
    return () => window.clearTimeout(timeout);
  }, [session, feedback?.id]);
  if (!feedback) return null;
  const {issue, kind} = feedback;
  const defaultMessage = issue.constraint === "list" && issue.allowedValues?.length
    ? t(kind === "error" ? "dataValidation.listErrorWithValues" : "dataValidation.listWarningWithValues", {values: issue.allowedValues.join(", ")})
    : t(messages[issue.constraint][kind]);
  const message = issue.sourceError ? getDataValidationSourceErrorMessage({code: issue.sourceError, message: ""}, t)
    : issue.message?.message?.trim() || defaultMessage;
  return <div role={kind === "error" ? "alert" : "status"} aria-live="polite" data-testid="workbook-validation-feedback"
    className={`fixed bottom-12 left-1/2 z-(--layer-toast) flex max-w-[min(420px,calc(100vw-32px))] -translate-x-1/2 items-start gap-2 rounded-md border px-3 py-2 text-xs shadow-popover ${kind === "error" ? "border-danger/40 bg-danger-subtle text-danger" : "border-warning/40 bg-warning-subtle text-warning"}`}>
    <span>{!issue.sourceError && issue.message?.title ? <strong className="block">{issue.message.title}</strong> : null}{message}</span>
    <button type="button" aria-label={t("feedback.dismiss")} title={t("feedback.dismiss")} className="rounded px-1 hover:bg-fg/5"
      onClick={() => session.clearValidationFeedback(feedback.id)}><CloseIcon /></button>
  </div>;
}
