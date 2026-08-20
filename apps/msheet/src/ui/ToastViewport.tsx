import { useEffect, useRef, useState, useSyncExternalStore } from "react";
import {
  getLatestUiFeedback,
  subscribeUiFeedback,
  type UiFeedbackCode,
  type UiFeedbackEvent,
} from "../ui-feedback";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

const FEEDBACK_KEYS: Record<UiFeedbackCode, UiMessageKey> = {
  calculationFailed: "feedback.calculationFailed",
  copied: "feedback.copied",
  cut: "feedback.cut",
  exported: "feedback.exported",
  imported: "feedback.imported",
  importFailed: "feedback.importFailed",
  hyperlinkBlocked: "feedback.hyperlinkBlocked",
  nativeOpened: "feedback.nativeOpened",
  nativeOpenFailed: "feedback.nativeOpenFailed",
  nativeSaved: "feedback.nativeSaved",
  pasted: "feedback.pasted",
  pasteFailed: "feedback.pasteFailed",
  saveFailed: "feedback.saveFailed",
  sheetAdded: "feedback.sheetAdded",
  sheetCopied: "feedback.sheetCopied",
  sheetDeleted: "feedback.sheetDeleted",
  sheetHidden: "feedback.sheetHidden",
  sheetMoved: "feedback.sheetMoved",
  sheetRenamed: "feedback.sheetRenamed",
  sheetTabColorCleared: "feedback.sheetTabColorCleared",
  sheetTabColorSet: "feedback.sheetTabColorSet",
  sheetUnhidden: "feedback.sheetUnhidden",
  workbookCreated: "feedback.workbookCreated",
  xlsxExportFailed: "feedback.xlsxExportFailed",
  xlsxOpened: "feedback.xlsxOpened",
  xlsxOpenedWithWarnings: "feedback.xlsxOpenedWithWarnings",
  xlsxOpenFailed: "feedback.xlsxOpenFailed",
  xlsxSaved: "feedback.xlsxSaved",
  xlsxSavedWithWarnings: "feedback.xlsxSavedWithWarnings",
};

function isErrorFeedback(code: UiFeedbackCode): boolean {
  return code === "calculationFailed"
    || code === "importFailed"
    || code === "hyperlinkBlocked"
    || code === "nativeOpenFailed"
    || code === "pasteFailed"
    || code === "saveFailed"
    || code === "xlsxExportFailed"
    || code === "xlsxOpenFailed";
}

function isWarningFeedback(code: UiFeedbackCode): boolean {
  return code === "xlsxOpenedWithWarnings" || code === "xlsxSavedWithWarnings";
}

export function ToastViewport() {
  const { t } = useUiStrings();
  const timersRef = useRef(new Map<number, number>());
  const latest = useSyncExternalStore(
    subscribeUiFeedback,
    getLatestUiFeedback,
    getLatestUiFeedback,
  );
  const [toasts, setToasts] = useState<UiFeedbackEvent[]>([]);

  useEffect(() => {
    if (!latest) return undefined;
    setToasts((current) => {
      const matching = current.filter((toast) => (
        toast.code === latest.code && toast.detail === latest.detail
      ));
      matching.forEach((toast) => {
        const timer = timersRef.current.get(toast.id);
        if (timer !== undefined) window.clearTimeout(timer);
        timersRef.current.delete(toast.id);
      });
      return [
        ...current.filter((toast) => (
          toast.id !== latest.id
          && (toast.code !== latest.code || toast.detail !== latest.detail)
        )),
        latest,
      ].slice(-3);
    });
    if (!latest.details?.length) {
      const timer = window.setTimeout(() => {
        setToasts((current) => current.filter((toast) => toast.id !== latest.id));
        timersRef.current.delete(latest.id);
      }, isErrorFeedback(latest.code) || isWarningFeedback(latest.code) ? 5200 : 2800);
      timersRef.current.set(latest.id, timer);
    }
    return undefined;
  }, [latest]);

  useEffect(() => () => {
    timersRef.current.forEach((timer) => window.clearTimeout(timer));
    timersRef.current.clear();
  }, []);

  return (
    <div
      className="pointer-events-none fixed bottom-16 right-4 z-[180] flex w-[min(360px,calc(100vw-32px))] flex-col items-end gap-2"
      data-testid="toast-viewport"
      aria-live="polite"
      aria-atomic="false"
    >
      {toasts.map((toast) => {
        const error = isErrorFeedback(toast.code);
        const warning = isWarningFeedback(toast.code);
        return (
          <div
            key={toast.id}
            role={error ? "alert" : "status"}
            className={`pointer-events-auto flex min-h-10 w-fit max-w-full items-start gap-2 rounded-lg border px-3 py-2 text-[12px] shadow-[0_12px_32px_rgba(15,23,42,0.18)] ${
              error
                ? "border-red-200 bg-red-50 text-red-800"
                : warning
                  ? "border-amber-300 bg-amber-50 text-amber-900"
                  : "border-gray-200 bg-gray-900 text-white"
            }`}
          >
            <span className="pt-0.5" aria-hidden>{error || warning ? "!" : "✓"}</span>
            <div className="min-w-0 flex-1">
              <div>{t(FEEDBACK_KEYS[toast.code], { detail: toast.detail ?? "" })}</div>
              {toast.details?.length ? (
                <details className="mt-1.5" data-testid="xlsx-warning-details">
                  <summary className="cursor-pointer select-none font-medium">
                    {t("feedback.compatibilityDetails", { count: toast.details.length })}
                  </summary>
                  <ul className="mt-1.5 max-h-40 list-disc space-y-1 overflow-y-auto pl-4 pr-1">
                    {toast.details.map((detail, index) => (
                      <li key={`${index}:${detail}`} className="break-words">{detail}</li>
                    ))}
                  </ul>
                </details>
              ) : null}
            </div>
            <button
              type="button"
              className="pointer-events-auto ml-1 rounded px-1 opacity-70 hover:opacity-100"
              aria-label={t("feedback.dismiss")}
              onClick={() => setToasts((current) => current.filter((entry) => entry.id !== toast.id))}
            >
              ×
            </button>
          </div>
        );
      })}
    </div>
  );
}
