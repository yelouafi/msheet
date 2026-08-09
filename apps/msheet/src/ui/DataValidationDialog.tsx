import { useCallback, useEffect, useId, useRef, useState } from "react";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useDataValidationDialogModel } from "./use-data-validation-dialog-model";
import { useUiStrings } from "./ui-i18n";
import { formatCellRange } from "./spreadsheet-ui-session";
import { getDataValidationSourceErrorMessage } from "./data-validation-source-error";
import { CheckIcon, RangeSelectIcon } from "./icons";
import type {
  DataValidationComparisonOperator,
  DataValidationNumericMode,
  SelectionRange,
} from "./spreadsheet-ui-session";

interface DataValidationDialogProps {
  onClose: () => void;
}

function splitValues(text: string): string[] {
  return text
    .split(/\r?\n/)
    .map((value) => value.trim())
    .filter((value) => value.length > 0);
}

function cloneRanges(ranges: readonly SelectionRange[]): SelectionRange[] {
  return ranges.map((range) => ({
    start: { ...range.start },
    end: { ...range.end },
  }));
}

function selectionKey(sheetId: string, ranges: readonly SelectionRange[]): string {
  return JSON.stringify({ sheetId, ranges });
}

type SourceKind =
  | "literal"
  | "range"
  | "namedRange"
  | "checkbox"
  | "customFormula"
  | DataValidationNumericMode;

function getDefaultComparisonOperands(kind: DataValidationNumericMode): [string, string] {
  switch (kind) {
    case "date":
      return ["1900-01-01", "9999-12-31"];
    case "time":
      return ["00:00:00", "23:59:59"];
    case "textLength":
      return ["0", "255"];
    case "wholeNumber":
    case "decimal":
      return ["0", "100"];
  }
}

export function DataValidationDialog({ onClose }: DataValidationDialogProps) {
  const { t } = useUiStrings();
  const { actions, viewModel } = useDataValidationDialogModel();
  const returnFocusToGrid = useGridFocusReturn();
  const dialogId = useId();
  const valuesId = useId();
  const formulaId = useId();
  const behaviorId = useId();
  const errorMessageId = useId();
  const inputMessageId = useId();
  const valuesRef = useRef<HTMLTextAreaElement>(null);
  const operandRef = useRef<HTMLInputElement>(null);
  const formulaRef = useRef<HTMLInputElement>(null);
  const targetSelectionRef = useRef({
    sheetId: viewModel.activeSheetId,
    ranges: cloneRanges(viewModel.selectionRanges),
    label: viewModel.selectionRangeText,
  });
  const rangePickingRef = useRef(false);
  const rangePickBaselineRef = useRef<string | null>(null);
  const rangePickDirtyRef = useRef(false);
  const rangeBeforePickRef = useRef<{ sheetId: string; text: string } | null>(null);
  const initialSourceKind: SourceKind = viewModel.activeRule?.condition.kind === "boolean"
    ? "checkbox"
    : viewModel.activeRule?.condition.kind === "customFormula"
      ? "customFormula"
      : viewModel.activeRule?.condition.kind === "number"
        ? viewModel.activeRule.condition.mode
        : viewModel.activeRule?.condition.kind === "list"
          ? viewModel.activeRule.condition.source.kind
          : "literal";
  const initialSource = viewModel.activeRule?.condition.kind === "list"
    ? viewModel.activeRule.condition.source
    : { kind: "literal" as const, values: [] };
  const initialComparisonMode = viewModel.activeRule?.condition.kind === "number"
    ? viewModel.activeRule.condition.mode
    : "decimal";
  const [defaultOperand, defaultOperand2] = getDefaultComparisonOperands(initialComparisonMode);
  const [sourceKind, setSourceKind] = useState<SourceKind>(initialSourceKind);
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
  const [numericOperator, setNumericOperator] = useState<DataValidationComparisonOperator>(() => (
    viewModel.activeRule?.condition.kind === "number"
      ? viewModel.activeRule.condition.operator
      : "between"
  ));
  const [operand, setOperand] = useState(() => viewModel.numericOperandText ?? defaultOperand);
  const [operand2, setOperand2] = useState(() => viewModel.numericOperand2Text ?? defaultOperand2);
  const [customFormula, setCustomFormula] = useState(() => viewModel.customFormulaText ?? "");
  const [invalidBehavior, setInvalidBehavior] = useState(() => viewModel.activeRule?.invalidBehavior ?? "reject");
  const [allowBlank, setAllowBlank] = useState(() => viewModel.activeRule?.allowBlank ?? true);
  const [inputMessage, setInputMessage] = useState(() => viewModel.activeRule?.inputMessage?.message ?? "");
  const [errorMessage, setErrorMessage] = useState(() => viewModel.activeRule?.errorMessage?.message ?? "");
  const [error, setError] = useState<string | null>(null);
  const [rangePicking, setRangePicking] = useState(false);
  const isNumericSource = sourceKind === "wholeNumber"
    || sourceKind === "decimal"
    || sourceKind === "date"
    || sourceKind === "time"
    || sourceKind === "textLength";
  const usesSecondOperand = numericOperator === "between" || numericOperator === "notBetween";
  const comparisonValueLabel = sourceKind === "date"
    ? t("dataValidation.dateValue")
    : sourceKind === "time"
      ? t("dataValidation.timeValue")
      : sourceKind === "textLength"
        ? t("dataValidation.textLengthValue")
        : t("dataValidation.numberValue");
  const comparisonMinimumLabel = sourceKind === "date"
    ? t("dataValidation.dateMinimum")
    : sourceKind === "time"
      ? t("dataValidation.timeMinimum")
      : sourceKind === "textLength"
        ? t("dataValidation.textLengthMinimum")
        : t("dataValidation.numberMinimum");
  const comparisonMaximumLabel = sourceKind === "date"
    ? t("dataValidation.dateMaximum")
    : sourceKind === "time"
      ? t("dataValidation.timeMaximum")
      : sourceKind === "textLength"
        ? t("dataValidation.textLengthMaximum")
        : t("dataValidation.numberMaximum");

  const restoreTargetSelection = useCallback(() => {
    actions.restoreSelection(
      targetSelectionRef.current.sheetId,
      targetSelectionRef.current.ranges,
    );
  }, [actions]);

  const stopRangePicking = useCallback(() => {
    rangePickingRef.current = false;
    rangePickBaselineRef.current = null;
    rangePickDirtyRef.current = false;
    setRangePicking(false);
  }, []);

  const cancelRangePicking = useCallback(() => {
    const previous = rangeBeforePickRef.current;
    if (previous) {
      setRangeSheetId(previous.sheetId);
      setRangeText(previous.text);
    }
    rangeBeforePickRef.current = null;
    stopRangePicking();
    restoreTargetSelection();
  }, [restoreTargetSelection, stopRangePicking]);

  const commitRangePicking = useCallback(() => {
    if (!rangePickingRef.current) return;

    const currentKey = selectionKey(viewModel.activeSheetId, viewModel.selectionRanges);
    if (rangePickDirtyRef.current || currentKey !== rangePickBaselineRef.current) {
      const range = viewModel.selectionRanges.length === 1
        ? viewModel.selectionRanges[0]
        : undefined;
      if (range) {
        setRangeSheetId(viewModel.activeSheetId);
        setRangeText(formatCellRange(range));
        setError(null);
      }
    }
    rangeBeforePickRef.current = null;
    stopRangePicking();
    restoreTargetSelection();
  }, [restoreTargetSelection, stopRangePicking, viewModel.activeSheetId, viewModel.selectionRanges]);

  const startRangePicking = useCallback(() => {
    rangeBeforePickRef.current = { sheetId: rangeSheetId, text: rangeText };
    rangePickBaselineRef.current = selectionKey(viewModel.activeSheetId, viewModel.selectionRanges);
    rangePickDirtyRef.current = false;
    rangePickingRef.current = true;
    setError(null);
    setRangePicking(true);
  }, [rangeSheetId, rangeText, viewModel.activeSheetId, viewModel.selectionRanges]);

  const closeDialog = useCallback(() => {
    rangePickingRef.current = false;
    restoreTargetSelection();
    onClose();
    returnFocusToGrid();
  }, [onClose, restoreTargetSelection, returnFocusToGrid]);

  useEffect(() => {
    (isNumericSource
      ? operandRef.current
      : sourceKind === "customFormula"
        ? formulaRef.current
        : valuesRef.current)?.focus();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      if (rangePickingRef.current) {
        cancelRangePicking();
      } else {
        closeDialog();
      }
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [cancelRangePicking, closeDialog]);

  useEffect(() => {
    if (!rangePicking) return;
    const currentKey = selectionKey(viewModel.activeSheetId, viewModel.selectionRanges);
    if (currentKey === rangePickBaselineRef.current) return;
    if (viewModel.selectionRanges.length !== 1) return;

    rangePickBaselineRef.current = currentKey;
    rangePickDirtyRef.current = true;
    setRangeSheetId(viewModel.activeSheetId);
    setRangeText(formatCellRange(viewModel.selectionRanges[0]!));
    setError(null);
  }, [rangePicking, viewModel.activeSheetId, viewModel.selectionRanges]);

  useEffect(() => {
    if (!rangePicking) return undefined;
    const handlePointerUp = () => commitRangePicking();
    document.addEventListener("pointerup", handlePointerUp);
    document.addEventListener("mouseup", handlePointerUp);
    return () => {
      document.removeEventListener("pointerup", handlePointerUp);
      document.removeEventListener("mouseup", handlePointerUp);
    };
  }, [commitRangePicking, rangePicking]);

  const submit = () => {
    if (sourceKind === "customFormula") {
      const result = actions.dispatchCommand({
        kind: "applyCustomFormulaRule",
        ranges: cloneRanges(targetSelectionRef.current.ranges),
        formula: customFormula,
        invalidBehavior,
        allowBlank,
        ...(inputMessage.trim() ? { inputMessage: { message: inputMessage.trim() } } : {}),
        ...(errorMessage.trim() ? { errorMessage: { message: errorMessage.trim() } } : {}),
      });
      if (!result.ok) {
        setError(t("dataValidation.invalidCustomFormula"));
        formulaRef.current?.focus();
        return;
      }
      closeDialog();
      return;
    }

    if (isNumericSource) {
      const result = actions.dispatchCommand({
        kind: "applyNumericRule",
        ranges: cloneRanges(targetSelectionRef.current.ranges),
        mode: sourceKind as DataValidationNumericMode,
        operator: numericOperator,
        operand,
        ...(usesSecondOperand ? { operand2 } : {}),
        invalidBehavior,
        allowBlank,
        ...(inputMessage.trim() ? { inputMessage: { message: inputMessage.trim() } } : {}),
        ...(errorMessage.trim() ? { errorMessage: { message: errorMessage.trim() } } : {}),
      });
      if (!result.ok) {
        setError(t(
          sourceKind === "date"
            ? "dataValidation.invalidDate"
            : sourceKind === "time"
              ? "dataValidation.invalidTime"
              : sourceKind === "textLength"
                ? "dataValidation.invalidTextLength"
                : "dataValidation.invalidNumber",
        ));
        operandRef.current?.focus();
        return;
      }
      closeDialog();
      return;
    }

    if (sourceKind === "checkbox") {
      const result = actions.dispatchCommand({
        kind: "applyCheckboxRule",
        ranges: cloneRanges(targetSelectionRef.current.ranges),
        invalidBehavior,
        allowBlank,
        ...(inputMessage.trim() ? { inputMessage: { message: inputMessage.trim() } } : {}),
        ...(errorMessage.trim() ? { errorMessage: { message: errorMessage.trim() } } : {}),
      });
      if (!result.ok) {
        setError(t("dataValidation.applyFailed"));
        valuesRef.current?.focus();
        return;
      }
      closeDialog();
      return;
    }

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
      ranges: cloneRanges(targetSelectionRef.current.ranges),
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
    restoreTargetSelection();
    actions.dispatchCommand({ kind: "clearSelectedRules" });
    closeDialog();
  };

  const sourceRangeField = (
    <label className="block">
      <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.sourceRange")}</span>
      <span className={`flex h-9 items-center rounded-lg border bg-white pl-3 pr-1.5 focus-within:ring-2 focus-within:ring-green-700/25 ${
        error ? "border-red-400 focus-within:border-red-500" : rangePicking ? "border-blue-500 focus-within:border-blue-600" : "border-gray-300 focus-within:border-green-700"
      }`}>
        <input
          data-testid="data-validation-source-range"
          className="min-w-0 flex-1 bg-transparent text-[13px] text-gray-900 outline-none"
          value={rangeText}
          readOnly={rangePicking}
          onChange={(event) => {
            setRangeText(event.target.value);
            setError(null);
          }}
          placeholder="A1:A3"
          aria-invalid={error ? "true" : undefined}
          data-picking={rangePicking ? "true" : "false"}
        />
        <button
          type="button"
          data-testid="data-validation-source-range-pick"
          aria-label={rangePicking ? t("dataValidation.donePicking") : t("dataValidation.pickSourceRange")}
          aria-pressed={rangePicking}
          title={rangePicking ? t("dataValidation.donePicking") : t("dataValidation.pickSourceRange")}
          className={`ml-2 flex h-7 w-7 shrink-0 items-center justify-center rounded-md border ${
            rangePicking
              ? "border-blue-600 bg-blue-600 text-white hover:bg-blue-700"
              : "border-gray-300 bg-white text-gray-600 hover:bg-gray-50"
          }`}
          onClick={() => {
            if (rangePicking) {
              commitRangePicking();
            } else {
              startRangePicking();
            }
          }}
        >
          {rangePicking ? <CheckIcon /> : <RangeSelectIcon />}
        </button>
      </span>
    </label>
  );

  const sourceSheetField = (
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
  );

  return (
    <div
      className={rangePicking
        ? "pointer-events-none fixed inset-0 z-50"
        : "fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4"}
      onMouseDown={(event) => {
        if (!rangePicking && event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("dataValidation.dialogLabel")}
        className={rangePicking
          ? "pointer-events-auto fixed left-4 top-4 w-[min(430px,calc(100vw-32px))] rounded-xl border border-blue-200 bg-white p-3 shadow-[0_12px_32px_rgba(15,23,42,0.18)]"
          : "w-full max-w-[430px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"}
        onSubmit={(event) => {
          event.preventDefault();
          if (!rangePicking) submit();
        }}
      >
        {rangePicking ? (
          <>
            <h2 className="text-[15px] font-semibold text-gray-900">{t("dataValidation.pickSourceRange")}</h2>
            <p className="mt-1 text-[12px] leading-5 text-gray-600">{t("dataValidation.pickingHint")}</p>
            <div className="mt-3 space-y-2">
              {sourceSheetField}
              {sourceRangeField}
            </div>
            <div className="mt-3 flex justify-end">
              <button
                type="button"
                className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
                onClick={cancelRangePicking}
              >
                {t("dataValidation.cancelPicking")}
              </button>
            </div>
          </>
        ) : (
          <>
            <h2 className="text-[18px] font-semibold text-gray-900">{t("dataValidation.title")}</h2>
            <p className="mt-1 text-[12px] text-gray-600">
              {t("dataValidation.appliesTo", { range: targetSelectionRef.current.label })}
            </p>

            <div className="mt-4 space-y-3">
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.source")}</span>
            <select
              data-testid="data-validation-source-kind"
              className="h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
              value={sourceKind}
              onChange={(event) => {
                const nextSourceKind = event.target.value as SourceKind;
                if (
                  nextSourceKind === "wholeNumber"
                  || nextSourceKind === "decimal"
                  || nextSourceKind === "date"
                  || nextSourceKind === "time"
                  || nextSourceKind === "textLength"
                ) {
                  const switchesWithinOrdinaryNumbers = (
                    sourceKind === "wholeNumber" || sourceKind === "decimal"
                  ) && (
                    nextSourceKind === "wholeNumber" || nextSourceKind === "decimal"
                  );
                  if (sourceKind !== nextSourceKind && !switchesWithinOrdinaryNumbers) {
                    const [nextOperand, nextOperand2] = getDefaultComparisonOperands(nextSourceKind);
                    setOperand(nextOperand);
                    setOperand2(nextOperand2);
                  }
                }
                setSourceKind(nextSourceKind);
                setError(null);
              }}
            >
              <option value="literal">{t("dataValidation.source.values")}</option>
              <option value="range">{t("dataValidation.source.range")}</option>
              <option value="namedRange">{t("dataValidation.source.namedRange")}</option>
              <option value="checkbox">{t("dataValidation.source.checkbox")}</option>
              <option value="wholeNumber">{t("dataValidation.source.wholeNumber")}</option>
              <option value="decimal">{t("dataValidation.source.decimal")}</option>
              <option value="date">{t("dataValidation.source.date")}</option>
              <option value="time">{t("dataValidation.source.time")}</option>
              <option value="textLength">{t("dataValidation.source.textLength")}</option>
              <option value="customFormula">{t("dataValidation.source.customFormula")}</option>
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
              {sourceSheetField}
              {sourceRangeField}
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

          {sourceKind === "customFormula" ? (
            <label htmlFor={formulaId} className="block">
              <span className="mb-1 block text-[13px] font-medium text-gray-900">
                {t("dataValidation.customFormula")}
              </span>
              <input
                id={formulaId}
                ref={formulaRef}
                data-testid="data-validation-custom-formula"
                inputMode="text"
                className="h-9 w-full rounded-lg border border-gray-300 bg-white px-3 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
                value={customFormula}
                aria-invalid={error ? "true" : undefined}
                onChange={(event) => {
                  setCustomFormula(event.target.value);
                  setError(null);
                }}
                placeholder={t("dataValidation.customFormulaPlaceholder")}
              />
            </label>
          ) : null}

          {isNumericSource ? (
            <div className="grid grid-cols-2 gap-2">
              <label className="col-span-2 block">
                <span className="mb-1 block text-[13px] font-medium text-gray-900">{t("dataValidation.comparison")}</span>
                <select
                  data-testid="data-validation-numeric-operator"
                  className="h-9 w-full rounded-lg border border-gray-300 bg-white px-2 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
                  value={numericOperator}
                  onChange={(event) => {
                    setNumericOperator(event.target.value as DataValidationComparisonOperator);
                    setError(null);
                  }}
                >
                  <option value="equal">{t("dataValidation.operator.equal")}</option>
                  <option value="notEqual">{t("dataValidation.operator.notEqual")}</option>
                  <option value="greaterThan">{t("dataValidation.operator.greaterThan")}</option>
                  <option value="lessThan">{t("dataValidation.operator.lessThan")}</option>
                  <option value="greaterThanOrEqual">{t("dataValidation.operator.greaterThanOrEqual")}</option>
                  <option value="lessThanOrEqual">{t("dataValidation.operator.lessThanOrEqual")}</option>
                  <option value="between">{t("dataValidation.operator.between")}</option>
                  <option value="notBetween">{t("dataValidation.operator.notBetween")}</option>
                </select>
              </label>
              <label className={usesSecondOperand ? "block" : "col-span-2 block"}>
                <span className="mb-1 block text-[13px] font-medium text-gray-900">
                  {usesSecondOperand ? comparisonMinimumLabel : comparisonValueLabel}
                </span>
                <input
                  ref={operandRef}
                  data-testid="data-validation-numeric-operand"
                  inputMode="text"
                  className="h-9 w-full rounded-lg border border-gray-300 bg-white px-3 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
                  value={operand}
                  aria-invalid={error ? "true" : undefined}
                  onChange={(event) => {
                    setOperand(event.target.value);
                    setError(null);
                  }}
                />
              </label>
              {usesSecondOperand ? (
                <label className="block">
                  <span className="mb-1 block text-[13px] font-medium text-gray-900">{comparisonMaximumLabel}</span>
                  <input
                    data-testid="data-validation-numeric-operand-2"
                    inputMode="text"
                    className="h-9 w-full rounded-lg border border-gray-300 bg-white px-3 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/25"
                    value={operand2}
                    aria-invalid={error ? "true" : undefined}
                    onChange={(event) => {
                      setOperand2(event.target.value);
                      setError(null);
                    }}
                  />
                </label>
              ) : null}
            </div>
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
          </>
        )}
      </form>
    </div>
  );
}
