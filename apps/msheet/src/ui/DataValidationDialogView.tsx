import {useMountedRef} from "./use-mounted-ref";
import { useCallback, useEffect, useId, useLayoutEffect, useRef, useState } from "react";
import type { WorkbookDataValidationDialogReadModel, DataValidationCommand, WorkbookDataValidationEditorResult } from "./spreadsheet-ui-session";
import type { DisplayLanguageSetting } from "./display-language";
import { DataValidationFormulaEntry } from "./DataValidationFormulaEntry";
import { ReferenceSelector } from "./ReferenceSelector";
import { getUiStrings } from "./ui-messages";
import { formatCellRange } from "./spreadsheet-ui-session";
import { getDataValidationSourceErrorMessage } from "./data-validation-source-error";
import { useReferencePickerInteractions } from "./use-reference-picker-interactions";
import type {
  DataValidationComparisonOperator,
  DataValidationNumericMode,
  FormulaReferenceEditState,
  FormulaReferenceEditInput,
  FormulaReferenceEditOutput,
  SelectionRange,
} from "./spreadsheet-ui-session";

export interface DataValidationDialogViewProps {
  onClose: () => void;
  returnFocusToGrid: () => void;
  displayLanguage: DisplayLanguageSetting;
  viewModel: WorkbookDataValidationDialogReadModel;
  readError?: string;
  actions: {
    formatFormulaReferenceRanges: (ranges: readonly SelectionRange[], refSheetId: string, editingSheetId: string) => string;
    isFormulaOperandInput: (value: string) => boolean;
    parseRangeText: (sheetId: string, text: string) => SelectionRange | null;
    restoreSelection: (sheetId: string, ranges: readonly SelectionRange[]) => void;
    startFormulaReferenceEdit: (input: FormulaReferenceEditInput) => FormulaReferenceEditOutput;
    dispatchCommand: (command: DataValidationCommand) => WorkbookDataValidationEditorResult | Promise<WorkbookDataValidationEditorResult>;
  };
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

type FormulaEntryTarget = "operand" | "operand2" | "customFormula";
type RangePickTarget = "sourceRange" | FormulaEntryTarget;

type RangePickBaseline =
  | { target: "sourceRange"; sheetId: string; text: string }
  | { target: FormulaEntryTarget; value: string };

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

export function DataValidationDialogView({ onClose, returnFocusToGrid, displayLanguage, actions, viewModel, readError }: DataValidationDialogViewProps) {
  const { t } = getUiStrings(displayLanguage);
  const [pending, setPending] = useState(false);
  const busy = useRef(false), active = useMountedRef();
  const dialogId = useId();
  const valuesId = useId();
  const operandId = useId();
  const operand2Id = useId();
  const formulaId = useId();
  const behaviorId = useId();
  const errorMessageId = useId();
  const inputMessageId = useId();
  const valuesRef = useRef<HTMLTextAreaElement>(null);
  const operandRef = useRef<HTMLInputElement>(null);
  const operand2Ref = useRef<HTMLInputElement>(null);
  const formulaRef = useRef<HTMLInputElement>(null);
  const targetSelectionRef = useRef({
    sheetId: viewModel.activeSheetId,
    ranges: cloneRanges(viewModel.selectionRanges),
    label: viewModel.selectionRangeText,
  });
  const selectionBeforePickRef = useRef<{
    sheetId: string;
    ranges: SelectionRange[];
  } | null>(null);
  const rangePickTargetRef = useRef<RangePickTarget | null>(null);
  const rangePickBaselineRef = useRef<string | null>(null);
  const rangeBeforePickRef = useRef<RangePickBaseline | null>(null);
  const formulaEntrySelectionRef = useRef<Partial<Record<
    FormulaEntryTarget,
    { start: number; end: number }
  >>>({});
  const formulaReferenceEditRef = useRef<{
    target: FormulaEntryTarget;
    state: FormulaReferenceEditState;
  } | null>(null);
  const formulaEditingSheetIdRef = useRef(viewModel.activeSheetId);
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
  const formulaEntryValuesRef = useRef<Record<FormulaEntryTarget, string>>({
    operand,
    operand2,
    customFormula,
  });
  const [invalidBehavior, setInvalidBehavior] = useState(() => viewModel.activeRule?.invalidBehavior ?? "reject");
  const [allowBlank, setAllowBlank] = useState(() => viewModel.activeRule?.allowBlank ?? true);
  const [inputMessage, setInputMessage] = useState(() => viewModel.activeRule?.inputMessage?.message ?? "");
  const [errorMessage, setErrorMessage] = useState(() => viewModel.activeRule?.errorMessage?.message ?? "");
  const [error, setError] = useState<string | null>(null);
  const [rangePickTarget, setRangePickTarget] = useState<RangePickTarget | null>(null);
  const rangePicking = rangePickTarget !== null;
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

  const restoreSelectionBeforePick = useCallback(() => {
    const snapshot = selectionBeforePickRef.current;
    selectionBeforePickRef.current = null;
    if (snapshot) actions.restoreSelection(snapshot.sheetId, snapshot.ranges);
  }, [actions]);

  const setFormulaEntryValue = useCallback((target: FormulaEntryTarget, value: string) => {
    formulaEntryValuesRef.current[target] = value;
    if (target === "operand") {
      setOperand(value);
    } else if (target === "operand2") {
      setOperand2(value);
    } else {
      setCustomFormula(value);
    }
    setError(null);
  }, []);

  const getFormulaEntryInput = useCallback((target: FormulaEntryTarget) => {
    if (target === "operand") return operandRef.current;
    if (target === "operand2") return operand2Ref.current;
    return formulaRef.current;
  }, []);

  const rememberFormulaEntrySelection = useCallback((
    target: FormulaEntryTarget,
    input: HTMLInputElement,
  ) => {
    formulaEntrySelectionRef.current[target] = {
      start: input.selectionStart ?? input.value.length,
      end: input.selectionEnd ?? input.value.length,
    };
  }, []);

  const focusFormulaEntry = useCallback((target: FormulaEntryTarget) => {
    window.requestAnimationFrame(() => {
      const input = getFormulaEntryInput(target);
      if (!input) return;
      const selection = formulaEntrySelectionRef.current[target];
      const cursor = selection?.end ?? input.value.length;
      input.focus();
      input.setSelectionRange(cursor, cursor);
      rememberFormulaEntrySelection(target, input);
    });
  }, [getFormulaEntryInput, rememberFormulaEntrySelection]);

  const applyFormulaReferenceSelection = useCallback((
    target: FormulaEntryTarget,
    ranges: readonly SelectionRange[],
    activeSheetId: string,
  ) => {
    const referenceRange = ranges[0];
    if (!referenceRange) return;
    const value = formulaEntryValuesRef.current[target];
    const selection = formulaEntrySelectionRef.current[target] ?? {
      start: value.length,
      end: value.length,
    };
    const activeState = formulaReferenceEditRef.current?.target === target
      ? formulaReferenceEditRef.current.state
      : null;
    const edit = actions.startFormulaReferenceEdit({
      value,
      label: actions.formatFormulaReferenceRanges(
        ranges,
        activeSheetId,
        formulaEditingSheetIdRef.current,
      ),
      selectionStart: selection.start,
      selectionEnd: selection.end,
      target: referenceRange.start,
      current: referenceRange.end,
      sheetId: activeSheetId,
      activeState,
      replaceNonFormulaValue: !actions.isFormulaOperandInput(value),
    });
    formulaReferenceEditRef.current = { target, state: edit.referenceState };
    formulaEntrySelectionRef.current[target] = {
      start: edit.cursor,
      end: edit.cursor,
    };
    setFormulaEntryValue(target, edit.value);
  }, [actions, setFormulaEntryValue]);

  const stopRangePicking = useCallback(() => {
    rangePickTargetRef.current = null;
    rangePickBaselineRef.current = null;
    formulaReferenceEditRef.current = null;
    setRangePickTarget(null);
  }, []);

  const cancelRangePicking = useCallback(() => {
    const previous = rangeBeforePickRef.current;
    if (previous?.target === "sourceRange") {
      setRangeSheetId(previous.sheetId);
      setRangeText(previous.text);
    } else if (previous) {
      setFormulaEntryValue(previous.target, previous.value);
    }
    const formulaTarget = previous?.target === "sourceRange" ? null : previous?.target;
    rangeBeforePickRef.current = null;
    stopRangePicking();
    restoreSelectionBeforePick();
    if (formulaTarget) focusFormulaEntry(formulaTarget);
  }, [focusFormulaEntry, restoreSelectionBeforePick, setFormulaEntryValue, stopRangePicking]);

  const commitRangePicking = useCallback(() => {
    const target = rangePickTargetRef.current;
    if (!target) return;

    const currentKey = selectionKey(viewModel.activeSheetId, viewModel.selectionRanges);
    if (currentKey !== rangePickBaselineRef.current) {
      if (target === "sourceRange") {
        const range = viewModel.selectionRanges.length === 1
          ? viewModel.selectionRanges[0]
          : undefined;
        if (range) {
          setRangeSheetId(viewModel.activeSheetId);
          setRangeText(formatCellRange(range));
          setError(null);
        }
      } else {
        applyFormulaReferenceSelection(
          target,
          viewModel.selectionRanges,
          viewModel.activeSheetId,
        );
      }
    }
    rangeBeforePickRef.current = null;
    stopRangePicking();
    restoreSelectionBeforePick();
    if (target !== "sourceRange") focusFormulaEntry(target);
  }, [
    applyFormulaReferenceSelection,
    focusFormulaEntry,
    restoreSelectionBeforePick,
    stopRangePicking,
    viewModel.activeSheetId,
    viewModel.selectionRanges,
  ]);

  const startSourceRangePicking = useCallback(() => {
    selectionBeforePickRef.current = {
      sheetId: viewModel.activeSheetId,
      ranges: cloneRanges(viewModel.selectionRanges),
    };
    rangeBeforePickRef.current = {
      target: "sourceRange",
      sheetId: rangeSheetId,
      text: rangeText,
    };
    rangePickBaselineRef.current = selectionKey(viewModel.activeSheetId, viewModel.selectionRanges);
    rangePickTargetRef.current = "sourceRange";
    setError(null);
    setRangePickTarget("sourceRange");
  }, [rangeSheetId, rangeText, viewModel.activeSheetId, viewModel.selectionRanges]);

  const startFormulaReferencePicking = useCallback((target: FormulaEntryTarget) => {
    const input = getFormulaEntryInput(target);
    if (input) rememberFormulaEntrySelection(target, input);
    rangeBeforePickRef.current = {
      target,
      value: formulaEntryValuesRef.current[target],
    };
    selectionBeforePickRef.current = {
      sheetId: viewModel.activeSheetId,
      ranges: cloneRanges(viewModel.selectionRanges),
    };
    formulaEditingSheetIdRef.current = targetSelectionRef.current.sheetId;
    formulaReferenceEditRef.current = null;
    rangePickBaselineRef.current = selectionKey(viewModel.activeSheetId, viewModel.selectionRanges);
    rangePickTargetRef.current = target;
    setError(null);
    setRangePickTarget(target);
  }, [getFormulaEntryInput, rememberFormulaEntrySelection, viewModel.activeSheetId, viewModel.selectionRanges]);

  const closeDialog = useCallback(() => {
    active.current = false;
    rangePickTargetRef.current = null;
    restoreTargetSelection();
    onClose();
    returnFocusToGrid();
  }, [onClose, restoreTargetSelection, returnFocusToGrid]);

  useReferencePickerInteractions({
    active: rangePicking,
    onCancel: cancelRangePicking,
  });

  // Focus in the mounting commit: a deferred passive effect could run after an
  // early Cancel has returned focus to the grid and strand focus on <body>.
  useLayoutEffect(() => {
    (isNumericSource
      ? operandRef.current
      : sourceKind === "customFormula"
        ? formulaRef.current
        : valuesRef.current)?.focus();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      if (rangePicking) return;
      event.preventDefault();
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [closeDialog, rangePicking]);

  useEffect(() => {
    const target = rangePickTargetRef.current;
    if (!target) return;
    const currentKey = selectionKey(viewModel.activeSheetId, viewModel.selectionRanges);
    if (currentKey === rangePickBaselineRef.current) return;
    if (viewModel.selectionRanges.length !== 1) return;

    rangePickBaselineRef.current = currentKey;
    if (target === "sourceRange") {
      const range = viewModel.selectionRanges[0];
      if (range) {
        setRangeSheetId(viewModel.activeSheetId);
        setRangeText(formatCellRange(range));
        setError(null);
      }
    } else {
      applyFormulaReferenceSelection(
        target,
        viewModel.selectionRanges,
        viewModel.activeSheetId,
      );
    }
  }, [
    applyFormulaReferenceSelection,
    rangePickTarget,
    viewModel.activeSheetId,
    viewModel.selectionRanges,
  ]);

  const dispatch = async (command: DataValidationCommand) => {
    if (busy.current || !active.current) return null;
    busy.current = true; setPending(true); setError(null);
    try {
      const result = await actions.dispatchCommand(command);
      return active.current ? result : null;
    } catch {
      if (active.current) setError(t("dataValidation.applyFailed"));
      return null;
    } finally {
      busy.current = false;
      if (active.current) setPending(false);
    }
  };

  const submit = async () => {
    if (sourceKind === "customFormula") {
      const result = await dispatch({
        kind: "applyCustomFormulaRule",
        ranges: cloneRanges(targetSelectionRef.current.ranges),
        formula: customFormula,
        invalidBehavior,
        allowBlank,
        ...(inputMessage.trim() ? { inputMessage: { message: inputMessage.trim() } } : {}),
        ...(errorMessage.trim() ? { errorMessage: { message: errorMessage.trim() } } : {}),
      });
      if (!result) return;
      if (!result.ok) {
        setError(t("dataValidation.invalidCustomFormula"));
        formulaRef.current?.focus();
        return;
      }
      closeDialog();
      return;
    }

    if (isNumericSource) {
      const result = await dispatch({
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
      if (!result) return;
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
      const result = await dispatch({
        kind: "applyCheckboxRule",
        ranges: cloneRanges(targetSelectionRef.current.ranges),
        invalidBehavior,
        allowBlank,
        ...(inputMessage.trim() ? { inputMessage: { message: inputMessage.trim() } } : {}),
        ...(errorMessage.trim() ? { errorMessage: { message: errorMessage.trim() } } : {}),
      });
      if (!result) return;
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
    const result = await dispatch({
      kind: "applyListRule",
      ranges: cloneRanges(targetSelectionRef.current.ranges),
      source,
      invalidBehavior,
      allowBlank,
      ...(inputMessage.trim() ? { inputMessage: { message: inputMessage.trim() } } : {}),
      ...(errorMessage.trim() ? { errorMessage: { message: errorMessage.trim() } } : {}),
    });
    if (!result) return;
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

  const clear = async () => {
    if (busy.current || !active.current) return;
    restoreTargetSelection();
    const result = await dispatch({ kind: "clearSelectedRules" });
    if (!result) return;
    if (!result.ok) {setError(t("dataValidation.applyFailed")); return;}
    closeDialog();
  };

  const sourceRangePicking = rangePickTarget === "sourceRange";

  const sourceRangeField = (
    <ReferenceSelector
      cancelLabel={t("dataValidation.cancelPicking")}
      doneLabel={t("dataValidation.donePicking")}
      inputTestId="data-validation-source-range"
      invalid={Boolean(error)}
      label={t("dataValidation.sourceRange")}
      pickLabel={t("dataValidation.pickSourceRange")}
      pickTestId="data-validation-source-range-pick"
      picking={sourceRangePicking}
      placeholder="A1:A3"
      readOnly={sourceRangePicking}
      size="md"
      tone="green"
      value={rangeText}
      onCancelPicking={cancelRangePicking}
      onPick={() => {
        if (sourceRangePicking) commitRangePicking();
        else startSourceRangePicking();
      }}
      onValueChange={(value) => {
        setRangeText(value);
        setError(null);
      }}
    />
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

  const renderFormulaEntry = (target: FormulaEntryTarget) => {
    const picking = rangePickTarget === target;
    const config = target === "operand"
      ? {
          id: operandId,
          label: usesSecondOperand ? comparisonMinimumLabel : comparisonValueLabel,
          ref: operandRef,
          testId: "data-validation-numeric-operand",
          value: operand,
        }
      : target === "operand2"
        ? {
            id: operand2Id,
            label: comparisonMaximumLabel,
            ref: operand2Ref,
            testId: "data-validation-numeric-operand-2",
            value: operand2,
          }
        : {
            id: formulaId,
            label: t("dataValidation.customFormula"),
            ref: formulaRef,
            testId: "data-validation-custom-formula",
            value: customFormula,
          };

    return (
      <DataValidationFormulaEntry
        cancelLabel={t("dataValidation.cancelPicking")}
        id={config.id}
        ref={config.ref}
        label={config.label}
        value={config.value}
        onValueChange={(value) => {
          formulaReferenceEditRef.current = null;
          setFormulaEntryValue(target, value);
        }}
        onSelectionActivity={(input) => rememberFormulaEntrySelection(target, input)}
        onCancelPicking={cancelRangePicking}
        onTogglePicking={() => {
          if (picking) {
            commitRangePicking();
          } else {
            startFormulaReferencePicking(target);
          }
        }}
        pickLabel={picking
          ? t("dataValidation.donePicking")
          : t("dataValidation.pickFormulaReference")}
        testId={config.testId}
        invalid={!!error}
        formulaOnly={target === "customFormula"}
        picking={picking}
        placeholder={target === "customFormula"
          ? t("dataValidation.customFormulaPlaceholder")
          : undefined}
      />
    );
  };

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
        aria-modal={!rangePicking}
        aria-label={t("dataValidation.dialogLabel")}
        className={rangePicking
          ? "pointer-events-auto fixed left-4 top-4 w-[min(430px,calc(100vw-32px))] rounded-xl border border-blue-200 bg-white p-3 shadow-[0_12px_32px_rgba(15,23,42,0.18)]"
          : "max-h-[calc(100dvh-32px)] overflow-y-auto w-full max-w-[430px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"}
        onSubmit={(event) => {
          event.preventDefault();
          if (!rangePicking) void submit();
        }}
      >
        <fieldset disabled={pending} aria-busy={pending} className="min-w-0 border-0 p-0">
        {rangePicking ? (
          <>
            <h2 className="text-[15px] font-semibold text-gray-900">
              {sourceRangePicking
                ? t("dataValidation.pickSourceRange")
                : t("dataValidation.pickFormulaReference")}
            </h2>
            <p className="mt-1 text-[12px] leading-5 text-gray-600">
              {sourceRangePicking
                ? t("dataValidation.pickingHint")
                : t("dataValidation.formulaPickingHint")}
            </p>
            <div className="mt-3 space-y-2">
              {sourceRangePicking ? (
                <>
                  {sourceSheetField}
                  {sourceRangeField}
                </>
              ) : rangePickTarget ? renderFormulaEntry(rangePickTarget as FormulaEntryTarget) : null}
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
                    setFormulaEntryValue("operand", nextOperand);
                    setFormulaEntryValue("operand2", nextOperand2);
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
            renderFormulaEntry("customFormula")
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
              <div className={usesSecondOperand ? "min-w-0" : "col-span-2 min-w-0"}>
                {renderFormulaEntry("operand")}
              </div>
              {usesSecondOperand ? (
                <div className="min-w-0">
                  {renderFormulaEntry("operand2")}
                </div>
              ) : null}
            </div>
          ) : null}

          {readError ? <p className="text-[12px] text-amber-700" role="alert">{readError}</p> : null}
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
            onClick={() => {void clear();}}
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
        </fieldset>
      </form>
    </div>
  );
}
