import { memo, useEffect } from "react";
import { useDataValidationFeedbackModel } from "./use-data-validation-feedback-model";
import { useUiStrings } from "./ui-i18n";
import {
  getDataValidationMessage,
  getDataValidationSourceErrorMessage,
} from "./data-validation-source-error";

export const DataValidationFeedback = memo(function DataValidationFeedback() {
  const { t } = useUiStrings();
  const { feedback, clearFeedback } = useDataValidationFeedbackModel();
  const isError = feedback?.kind === "error";

  useEffect(() => {
    if (!feedback) return undefined;
    const timer = window.setTimeout(() => {
      clearFeedback();
    }, 5200);
    return () => window.clearTimeout(timer);
  }, [clearFeedback, feedback]);

  if (!feedback) return null;

  return (
    <div
      role={isError ? "alert" : "status"}
      aria-live="polite"
      className={`pointer-events-none fixed bottom-12 left-1/2 z-[60] flex max-w-[min(420px,calc(100vw-32px))] -translate-x-1/2 items-start gap-2 rounded-md border px-3 py-2 text-[12px] shadow-lg ${
        isError
          ? "border-red-300 bg-red-50 text-red-950"
          : "border-amber-300 bg-amber-50 text-amber-950"
      }`}
      data-testid="data-validation-feedback"
    >
      <span data-testid="data-validation-feedback-message">
        {feedback.sourceError
          ? getDataValidationSourceErrorMessage(feedback.sourceError, t)
          : getDataValidationMessage(feedback.message, t, feedback.messageCode)}
      </span>
      <button
        type="button"
        className={`pointer-events-auto rounded px-1 ${
          isError
            ? "text-red-800 hover:bg-red-100"
            : "text-amber-800 hover:bg-amber-100"
        }`}
        aria-label={t("feedback.dismiss")}
        onClick={clearFeedback}
      >
        ×
      </button>
    </div>
  );
});
