import { useCallback, useEffect, useId, useRef, useState } from "react";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useDataValidationDialogModel } from "./use-data-validation-dialog-model";
import { useUiStrings } from "./ui-i18n";

interface DataValidationDialogProps {
  onClose: () => void;
}

function splitValues(text: string): string[] {
  return text
    .split(/\r?\n/)
    .map((value) => value.trim())
    .filter((value) => value.length > 0);
}

export function DataValidationDialog({ onClose }: DataValidationDialogProps) {
  const { t } = useUiStrings();
  const { actions, viewModel } = useDataValidationDialogModel();
  const returnFocusToGrid = useGridFocusReturn();
  const dialogId = useId();
  const valuesId = useId();
  const behaviorId = useId();
  const errorMessageId = useId();
  const inputMessageId = useId();
  const valuesRef = useRef<HTMLTextAreaElement>(null);
  const [values, setValues] = useState(() => viewModel.activeRule?.condition.kind === "list"
    ? viewModel.activeRule.condition.values.join("\n")
    : "");
  const [invalidBehavior, setInvalidBehavior] = useState(() => viewModel.activeRule?.invalidBehavior ?? "reject");
  const [allowBlank, setAllowBlank] = useState(() => viewModel.activeRule?.allowBlank ?? true);
  const [inputMessage, setInputMessage] = useState(() => viewModel.activeRule?.inputMessage?.message ?? "");
  const [errorMessage, setErrorMessage] = useState(() => viewModel.activeRule?.errorMessage?.message ?? "");
  const [error, setError] = useState<string | null>(null);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    valuesRef.current?.focus();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [closeDialog]);

  const submit = () => {
    const list = splitValues(values);
    const result = actions.dispatchCommand({
      kind: "applyListRule",
      values: list,
      invalidBehavior,
      allowBlank,
      ...(inputMessage.trim() ? { inputMessage: { message: inputMessage.trim() } } : {}),
      ...(errorMessage.trim() ? { errorMessage: { message: errorMessage.trim() } } : {}),
    });
    if (!result.ok) {
      setError(result.code === "invalidRule" ? t("dataValidation.invalidList") : t("dataValidation.applyFailed"));
      valuesRef.current?.focus();
      return;
    }
    closeDialog();
  };

  const clear = () => {
    actions.dispatchCommand({ kind: "clearSelectedRules" });
    closeDialog();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("dataValidation.dialogLabel")}
        className="w-full max-w-[430px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">{t("dataValidation.title")}</h2>
        <p className="mt-1 text-[12px] text-gray-600">
          {t("dataValidation.appliesTo", { range: viewModel.selectionRangeText })}
        </p>

        <div className="mt-4 space-y-3">
          <label htmlFor={valuesId} className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.listValues")}</span>
            <textarea
              id={valuesId}
              ref={valuesRef}
              data-testid="data-validation-values-input"
              className="min-h-24 w-full resize-y rounded-lg border border-gray-300 bg-white px-3 py-2 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
              value={values}
              aria-invalid={error ? "true" : undefined}
              onChange={(event) => {
                setValues(event.target.value);
                setError(null);
              }}
              placeholder={t("dataValidation.listPlaceholder")}
            />
          </label>

          {error ? <p className="text-[12px] text-red-600" role="alert">{error}</p> : null}

          <label htmlFor={behaviorId} className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.invalidBehavior")}</span>
            <select
              id={behaviorId}
              data-testid="data-validation-invalid-behavior"
              className="h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
              value={invalidBehavior}
              onChange={(event) => setInvalidBehavior(event.target.value as "allow" | "warn" | "reject")}
            >
              <option value="reject">{t("dataValidation.behavior.reject")}</option>
              <option value="warn">{t("dataValidation.behavior.warn")}</option>
              <option value="allow">{t("dataValidation.behavior.allow")}</option>
            </select>
          </label>

          <label className="flex items-center gap-2 text-[13px] text-gray-900">
            <input
              type="checkbox"
              data-testid="data-validation-allow-blank"
              className="h-4 w-4 rounded accent-green-700"
              checked={allowBlank}
              onChange={(event) => setAllowBlank(event.target.checked)}
            />
            {t("dataValidation.allowBlank")}
          </label>

          <label htmlFor={inputMessageId} className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.inputMessage")}</span>
            <input
              id={inputMessageId}
              data-testid="data-validation-input-message"
              className="h-9 w-full rounded-lg border border-gray-300 bg-white px-3 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
              value={inputMessage}
              onChange={(event) => setInputMessage(event.target.value)}
            />
          </label>

          <label htmlFor={errorMessageId} className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.errorMessage")}</span>
            <input
              id={errorMessageId}
              data-testid="data-validation-error-message"
              className="h-9 w-full rounded-lg border border-gray-300 bg-white px-3 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
              value={errorMessage}
              onChange={(event) => setErrorMessage(event.target.value)}
            />
          </label>
        </div>

        <div className="mt-5 flex justify-between gap-2">
          <button
            type="button"
            className="rounded-lg px-3 py-2 text-[13px] text-red-700 hover:bg-red-50"
            onClick={clear}
          >
            {t("dataValidation.clear")}
          </button>
          <div className="flex gap-2">
            <button
              type="button"
              className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
              onClick={closeDialog}
            >
              {t("dataValidation.cancel")}
            </button>
            <button
              type="submit"
              className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
            >
              {t("dataValidation.apply")}
            </button>
          </div>
        </div>
      </form>
    </div>
  );
}

