import { useCallback, useEffect, useId, useRef, useState } from "react";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useDataValidationDialogModel } from "./use-data-validation-dialog-model";
import { useUiStrings } from "./ui-i18n";
import { formatCellRange } from "./spreadsheet-ui-session";
import { getDataValidationSourceErrorMessage } from "./data-validation-source-error";

interface DataValidationDialogProps {
  onClose: () => void;
}

function splitValues(text: string): string[] {
  return text
    .split(/\r?\n/)
    .map((value) => value.trim())
    .filter((value) => value.length > 0);
}

type SourceKind = "literal" | "range" | "namedRange";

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
  const initialSource = viewModel.activeRule?.condition.kind === "list"
    ? viewModel.activeRule.condition.source
    : { kind: "literal" as const, values: [] };
  const [sourceKind, setSourceKind] = useState<SourceKind>(initialSource.kind);
  const [values, setValues] = useState(() => initialSource.kind === "literal"
    ? initialSource.values.join("\n")
    : "");
  const [rangeSheetId, setRangeSheetId] = useState(() => initialSource.kind === "range"
    ? initialSource.sheetId
    : viewModel.activeSheetId);
  const [rangeText, setRangeText] = useState(() => initialSource.kind === "range"
    ? formatCellRange(initialSource.range)
    : "A1:A3");
  const [namedRangeName, setNamedRangeName] = useState(() => initialSource.kind === "namedRange"
    ? initialSource.name
    : viewModel.namedRangeNames[0] ?? "");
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
    let source:
      | { kind: "literal"; values: string[] }
      | { kind: "range"; sheetId: string; range: { start: { row: number; col: number }; end: { row: number; col: number } } }
      | { kind: "namedRange"; name: string };
    if (sourceKind === "literal") {
      source = { kind: "literal", values: splitValues(values) };
    } else if (sourceKind === "range") {
      const range = actions.parseRangeText(rangeSheetId, rangeText);
      if (!range) {
        setError(t("dataValidation.invalidRange"));
        return;
      }
      source = { kind: "range", sheetId: rangeSheetId, range };
    } else {
      const name = namedRangeName.trim();
      if (!name || !viewModel.namedRangeNames.some((candidate) => candidate.toLocaleLowerCase() === name.toLocaleLowerCase())) {
        setError(t("dataValidation.invalidNamedRange"));
        return;
      }
      source = { kind: "namedRange", name };
    }
    const result = actions.dispatchCommand({
      kind: "applyListRule",
      source,
      invalidBehavior,
      allowBlank,
      ...(inputMessage.trim() ? { inputMessage: { message: inputMessage.trim() } } : {}),
      ...(errorMessage.trim() ? { errorMessage: { message: errorMessage.trim() } } : {}),
    });
    if (!result.ok) {
      setError(
        result.code === "invalidRule"
          ? sourceKind === "literal" ? t("dataValidation.invalidList") : t("dataValidation.applyFailed")
          : t("dataValidation.applyFailed"),
      );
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
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.source")}</span>
            <select
              data-testid="data-validation-source-kind"
              className="h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
              value={sourceKind}
              onChange={(event) => {
                setSourceKind(event.target.value as SourceKind);
                setError(null);
              }}
            >
              <option value="literal">{t("dataValidation.source.values")}</option>
              <option value="range">{t("dataValidation.source.range")}</option>
              <option value="namedRange">{t("dataValidation.source.namedRange")}</option>
            </select>
          </label>

          {sourceKind === "literal" ? (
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
          ) : null}

          {sourceKind === "range" ? (
            <div className="space-y-2">
              <label className="block">
                <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.sourceSheet")}</span>
                <select
                  data-testid="data-validation-source-sheet"
                  className="h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
                  value={rangeSheetId}
                  onChange={(event) => setRangeSheetId(event.target.value)}
                >
                  {viewModel.sourceSheets.map((sheet) => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}
                  {!viewModel.sourceSheets.some((sheet) => sheet.id === rangeSheetId) && rangeSheetId ? (
                    <option value={rangeSheetId}>{rangeSheetId}</option>
                  ) : null}
                </select>
              </label>
              <label className="block">
                <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.sourceRange")}</span>
                <input
                  data-testid="data-validation-source-range"
                  className="h-9 w-full rounded-lg border border-gray-300 bg-white px-3 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
                  value={rangeText}
                  onChange={(event) => {
                    setRangeText(event.target.value);
                    setError(null);
                  }}
                  placeholder="A1:A3"
                />
              </label>
            </div>
          ) : null}

          {sourceKind === "namedRange" ? (
            <label className="block">
              <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.sourceNamedRange")}</span>
              <select
                data-testid="data-validation-source-named-range"
                className="h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
                value={namedRangeName}
                onChange={(event) => setNamedRangeName(event.target.value)}
              >
                <option value="">{t("dataValidation.sourceChooseNamedRange")}</option>
                {viewModel.namedRangeNames.map((name) => <option key={name} value={name}>{name}</option>)}
              </select>
            </label>
          ) : null}

          {viewModel.sourceError ? (
            <p className="text-[12px] text-amber-700" role="alert">
              {getDataValidationSourceErrorMessage(viewModel.sourceError, t)}
            </p>
          ) : null}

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
