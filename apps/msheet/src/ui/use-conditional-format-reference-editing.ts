import {
  useEffect,
  useMemo,
  useRef,
  useState,
  type FocusEvent,
} from "react";
import {
  type CellCoord,
  type FormulaReferenceEditState,
  type SelectionRange,
  type SpreadsheetReferenceHighlightSource,
} from "./spreadsheet-ui-session";
import type { ConditionalFormatSessionBridge } from "./conditional-format-session-bridge";
import {
  isFormulaOperandInput,
} from "./conditional-format-operand-input";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import type { ConditionalFormatFormMode } from "./use-conditional-format-rule-form";

type SelectionRangesListener = (
  nextRanges: SelectionRange[],
  activeSheetId: string,
) => void;

interface UseConditionalFormatReferenceEditingArgs {
  conditionalFormatSession: ConditionalFormatSessionBridge;
  formMode: ConditionalFormatFormMode;
  getActiveSheetId: () => string;
  getCurrentSelectionRanges: () => SelectionRange[];
  getReferenceTargetValue: (target: ConditionalFormatReferenceTarget) => string;
  parsedRanges: SelectionRange[] | null;
  rangeSeparator: string;
  setRangeText: (value: string) => void;
  setReferenceTargetValue: (
    target: ConditionalFormatReferenceTarget,
    value: string,
  ) => void;
  subscribeSelectionRanges: (listener: SelectionRangesListener) => () => void;
}

export function useConditionalFormatReferenceEditing({
  conditionalFormatSession,
  formMode,
  getActiveSheetId,
  getCurrentSelectionRanges,
  getReferenceTargetValue,
  parsedRanges,
  rangeSeparator,
  setRangeText,
  setReferenceTargetValue,
  subscribeSelectionRanges,
}: UseConditionalFormatReferenceEditingArgs) {
  const [activeReferenceTarget, setActiveReferenceTarget] =
    useState<ConditionalFormatReferenceTarget | null>(null);
  const [pickingReferenceTarget, setPickingReferenceTarget] =
    useState<ConditionalFormatReferenceTarget | null>(null);
  const inputRefs = useRef<Partial<Record<ConditionalFormatReferenceTarget, HTMLInputElement>>>({});
  const inputSelectionRef = useRef<Partial<Record<
    ConditionalFormatReferenceTarget,
    { start: number; end: number }
  >>>({});
  const selectionCaptureBaselineRef = useRef<SelectionRange[] | null>(null);
  const formulaReferenceEditRef = useRef<{
    target: ConditionalFormatReferenceTarget;
    state: FormulaReferenceEditState;
    value: string;
  } | null>(null);
  const replaceOnNextReferenceRef = useRef<Partial<
    Record<ConditionalFormatReferenceTarget, boolean>
  >>({});
  const referenceEditingSheetIdRef = useRef(getActiveSheetId());

  const rememberInputSelection = (
    target: ConditionalFormatReferenceTarget,
    input: HTMLInputElement,
  ) => {
    inputSelectionRef.current[target] = {
      start: input.selectionStart ?? input.value.length,
      end: input.selectionEnd ?? input.value.length,
    };
  };

  const focusReferenceTarget = (
    target: ConditionalFormatReferenceTarget,
    event: FocusEvent<HTMLInputElement>,
  ) => {
    if (activeReferenceTarget !== target) {
      formulaReferenceEditRef.current = null;
    }
    if (pickingReferenceTarget && pickingReferenceTarget !== target) {
      setPickingReferenceTarget(null);
    }
    referenceEditingSheetIdRef.current = getActiveSheetId();
    setActiveReferenceTarget(target);
    selectionCaptureBaselineRef.current = getCurrentSelectionRanges();
    rememberInputSelection(target, event.currentTarget);
  };

  const registerReferenceInput = (target: ConditionalFormatReferenceTarget) =>
    (node: HTMLInputElement | null) => {
      if (node) {
        inputRefs.current[target] = node;
      } else {
        delete inputRefs.current[target];
      }
    };

  const handleReferenceInputActivity = (target: ConditionalFormatReferenceTarget) =>
    (event: { currentTarget: HTMLInputElement }) => {
      rememberInputSelection(target, event.currentTarget);
    };

  const handleReferenceInputChange = (
    target: ConditionalFormatReferenceTarget,
    setter: (value: string) => void,
  ) => (event: { currentTarget: HTMLInputElement }) => {
    formulaReferenceEditRef.current = null;
    delete replaceOnNextReferenceRef.current[target];
    setter(event.currentTarget.value);
    rememberInputSelection(target, event.currentTarget);
  };

  const restoreReferenceInputFocus = (
    target: ConditionalFormatReferenceTarget,
    cursor: number,
  ) => {
    window.requestAnimationFrame(() => {
      const input = inputRefs.current[target];
      if (!input) return;
      input.focus();
      input.setSelectionRange(cursor, cursor);
      rememberInputSelection(target, input);
    });
  };

  const insertReferenceIntoFormulaTarget = (
    target: ConditionalFormatReferenceTarget,
    label: string,
    referenceAnchor: CellCoord,
    referenceCurrent: CellCoord,
    referenceSheetId: string,
  ) => {
    const activeEdit = formulaReferenceEditRef.current?.target === target
      ? formulaReferenceEditRef.current
      : null;
    const currentValue = activeEdit?.value ?? getReferenceTargetValue(target);
    const activeState = activeEdit?.state ?? null;
    const storedSelection = inputSelectionRef.current[target] ?? {
      start: currentValue.length,
      end: currentValue.length,
    };
    const replaceOnNextReference = replaceOnNextReferenceRef.current[target] === true;
    const edit = conditionalFormatSession.startFormulaReferenceEdit({
      value: currentValue,
      label,
      selectionStart: storedSelection.start,
      selectionEnd: storedSelection.end,
      target: referenceAnchor,
      current: referenceCurrent,
      sheetId: referenceSheetId,
      activeState,
      replaceNonFormulaValue: replaceOnNextReference || (
        target !== "formulaValue"
        && !isFormulaOperandInput(currentValue, conditionalFormatSession)
      ),
    });

    delete replaceOnNextReferenceRef.current[target];
    formulaReferenceEditRef.current = {
      target,
      state: edit.referenceState,
      value: edit.value,
    };
    setReferenceTargetValue(target, edit.value);
    restoreReferenceInputFocus(target, edit.cursor);
  };

  const referenceInputClass = (
    target: ConditionalFormatReferenceTarget,
    baseClassName: string,
    options: { invalid?: boolean } = {},
  ) => {
    const borderClass = options.invalid
      ? "border-red-400"
      : activeReferenceTarget === target
        ? "border-blue-500 ring-2 ring-blue-100"
        : "border-gray-300";
    return `${baseClassName} ${borderClass}`;
  };

  const clearReferenceTarget = () => {
    setActiveReferenceTarget(null);
    setPickingReferenceTarget(null);
    selectionCaptureBaselineRef.current = null;
    formulaReferenceEditRef.current = null;
    replaceOnNextReferenceRef.current = {};
  };

  const toggleReferencePicking = (target: ConditionalFormatReferenceTarget) => {
    if (pickingReferenceTarget === target) {
      clearReferenceTarget();
      return;
    }

    const input = inputRefs.current[target];
    if (!input) return;
    formulaReferenceEditRef.current = null;
    referenceEditingSheetIdRef.current = getActiveSheetId();
    selectionCaptureBaselineRef.current = getCurrentSelectionRanges();
    setActiveReferenceTarget(target);
    setPickingReferenceTarget(target);
    const isStopValue = target === "minStopValue"
      || target === "midStopValue"
      || target === "maxStopValue";
    const replaceLiteral = isStopValue && !/^[=+]/.test(input.value.trimStart());
    replaceOnNextReferenceRef.current[target] = replaceLiteral;
    const selection = replaceLiteral
      ? { start: 0, end: input.value.length }
      : inputSelectionRef.current[target] ?? {
        start: input.value.length,
        end: input.value.length,
      };
    input.setSelectionRange(selection.start, selection.end);
    input.focus();
    input.setSelectionRange(selection.start, selection.end);
    rememberInputSelection(target, input);
  };

  const activeReferenceTargetValue = activeReferenceTarget
    && activeReferenceTarget !== "applyRange"
    ? getReferenceTargetValue(activeReferenceTarget)
    : "";

  const activeReferenceHighlightSource = useMemo<
    SpreadsheetReferenceHighlightSource | null
  >(() => {
    if (!formMode || !activeReferenceTarget) return null;
    if (activeReferenceTarget === "applyRange") {
      return {
        kind: "conditionalFormat",
        target: "applyRange",
        ranges: parsedRanges,
      };
    }

    return {
      kind: "conditionalFormat",
      target: "formulaInput",
      input: activeReferenceTargetValue,
    };
  }, [
    activeReferenceTarget,
    activeReferenceTargetValue,
    formMode,
    parsedRanges,
  ]);

  useEffect(() => {
    if (activeReferenceHighlightSource) {
      conditionalFormatSession.dispatchReferenceHighlightCommand(
        conditionalFormatSession.createSetReferenceHighlightCommand(activeReferenceHighlightSource),
      );
      return;
    }

    conditionalFormatSession.dispatchReferenceHighlightCommand(
      conditionalFormatSession.clearReferenceHighlightCommand,
    );
  }, [activeReferenceHighlightSource, conditionalFormatSession]);

  useEffect(() => () => {
    conditionalFormatSession.dispatchReferenceHighlightCommand(
      conditionalFormatSession.clearReferenceHighlightCommand,
    );
  }, [conditionalFormatSession]);

  useEffect(() => {
    if (!formMode || !activeReferenceTarget) return undefined;

    return subscribeSelectionRanges((nextRanges, activeSheetId) => {
      if (selectionCaptureBaselineRef.current === nextRanges) return;

      selectionCaptureBaselineRef.current = nextRanges;
      const nextRangeText = conditionalFormatSession.formatRanges(nextRanges, rangeSeparator);

      if (activeReferenceTarget === "applyRange") {
        setRangeText(nextRangeText);
        return;
      }

      const referenceRange = nextRanges[0];
      if (!referenceRange) return;
      const nextFormulaReferenceText = conditionalFormatSession.formatFormulaReferenceRanges(
        nextRanges,
        activeSheetId,
        rangeSeparator,
        referenceEditingSheetIdRef.current,
      );
      insertReferenceIntoFormulaTarget(
        activeReferenceTarget,
        nextFormulaReferenceText,
        referenceRange.start,
        referenceRange.end,
        activeSheetId,
      );
    });
  });

  return {
    clearReferenceTarget,
    focusReferenceTarget,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    referenceInputClass,
    registerReferenceInput,
    pickingReferenceTarget,
    toggleReferencePicking,
  };
}
