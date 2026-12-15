import {useSyncExternalStore} from "react";
import {MessageBanner} from "./WorkbookMessageBanner";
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

/** The session's validation feedback as a message-area row. The session owns it: it clears on the next command or on
 * dismissal (`clearValidationFeedback`) and does not time out. */
export function WorkbookValidationFeedback({session, displayLanguage}: {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting}) {
  const feedback = useSyncExternalStore(session.subscribe, session.snapshot).validationFeedback, {t} = getUiStrings(displayLanguage);
  if (!feedback) return null;
  const {issue, kind} = feedback;
  const defaultMessage = issue.constraint === "list" && issue.allowedValues?.length
    ? t(kind === "error" ? "dataValidation.listErrorWithValues" : "dataValidation.listWarningWithValues", {values: issue.allowedValues.join(", ")})
    : t(messages[issue.constraint][kind]);
  const message = issue.sourceError ? getDataValidationSourceErrorMessage({code: issue.sourceError, message: ""}, t)
    : issue.message?.message?.trim() || defaultMessage;
  return <MessageBanner tone={kind === "error" ? "danger" : "warning"} role={kind === "error" ? "alert" : "status"} testId="workbook-validation-feedback"
    dismissLabel={t("feedback.dismiss")} onDismiss={() => session.clearValidationFeedback(feedback.id)}>
    <span>{!issue.sourceError && issue.message?.title ? <strong className="block">{issue.message.title}</strong> : null}{message}</span>
  </MessageBanner>;
}
