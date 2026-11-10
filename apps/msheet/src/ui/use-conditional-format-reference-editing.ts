import {useEffect, useId, useMemo, useRef, useState, useSyncExternalStore} from "react";
import type {SelectionRange, WorkbookConditionalFormatReferenceDraft} from "./spreadsheet-ui-session";
import type {ConditionalFormatSessionBridge} from "./conditional-format-session-bridge";
import type {ConditionalFormatReferenceTarget} from "./conditional-format-reference-target";
import type {ConditionalFormatFormMode} from "./use-conditional-format-rule-form";
import type {ReferencePicker, ReferencePickFieldOptions} from "./controls/use-reference-pick-field";
import {BLOCKING_DIALOG_SELECTOR} from "./kit/ModalDialog";

/** The rule form's reference fields: each picks from the grid through the session's one pick API. */
export interface ConditionalFormatReferenceEditing {
  /** One of the form's fields is picking from the grid (Save then commits the pick and validates the result). */
  readonly picking: boolean;
  /** The grid pick for a field. Applies to only takes ranges on the panel's sheet; operands, formulas and stop values
   * take a formula reference (sheet-qualified off the panel's sheet) inserted at the caret. A commit replaces the
   * field's draft. */
  pickOptions(target: ConditionalFormatReferenceTarget): ReferencePickFieldOptions;
  /** A reference field took focus: the grid highlights the references in its draft. */
  focusReferenceTarget(target: ConditionalFormatReferenceTarget): void;
  /** Focus moved to a control without references: the highlight ends (an active pick continues). */
  clearReferenceTarget(): void;
  /** Save while a field picks: the pick commits into its field first. `rejected` keeps picking (a cross-sheet pick into
   * Applies to); `none` when no field of this form picks. */
  commitActivePick(): "none" | "committed" | "rejected";
  /** The form starts over (new, edit, close): an active pick ends without a reference and restores the selection. */
  cancelActivePick(): void;
}

interface UseConditionalFormatReferenceEditingArgs {
  conditionalFormatSession: ConditionalFormatSessionBridge;
  picker: ReferencePicker;
  ownerSheetId: string;
  formMode: ConditionalFormatFormMode;
  getReferenceTargetValue: (target: ConditionalFormatReferenceTarget) => string;
  parsedRanges: SelectionRange[] | null;
  setReferenceTargetValue: (target: ConditionalFormatReferenceTarget, value: string) => void;
}

/** A pick's keys belong to the topmost surface: a finder or modal opened over the panel takes them. */
const isTopmost = () => !document.querySelector(BLOCKING_DIALOG_SELECTOR);

export function useConditionalFormatReferenceEditing({
  conditionalFormatSession,
  picker,
  ownerSheetId,
  formMode,
  getReferenceTargetValue,
  parsedRanges,
  setReferenceTargetValue,
}: UseConditionalFormatReferenceEditingArgs): ConditionalFormatReferenceEditing {
  const [activeReferenceTarget, setActiveReferenceTarget] = useState<ConditionalFormatReferenceTarget | null>(null);
  const pickId = useId();
  const latest = useRef({picker, ownerSheetId, setReferenceTargetValue});
  latest.current = {picker, ownerSheetId, setReferenceTargetValue};

  const editing = useMemo<Omit<ConditionalFormatReferenceEditing, "picking">>(() => {
    const prefix = `${pickId}:`;
    const activeTarget = () => {
      const targetId = latest.current.picker.snapshot().referencePick?.targetId;
      return targetId?.startsWith(prefix) ? targetId.slice(prefix.length) as ConditionalFormatReferenceTarget : null;
    };
    return {
      pickOptions: (target) => ({
        picker: latest.current.picker, targetId: `${prefix}${target}`, isTopmost,
        ...(target === "applyRange"
          ? {mode: "range" as const, axes: "whole" as const, allowMultiple: true, sheetPolicy: "owner" as const}
          : {mode: "formula" as const, allowMultiple: true, sheetPolicy: "any" as const}),
        ownerSheetId: latest.current.ownerSheetId,
        onCommit: (result) => latest.current.setReferenceTargetValue(target, result.value),
      }),
      focusReferenceTarget: setActiveReferenceTarget,
      clearReferenceTarget: () => setActiveReferenceTarget(null),
      commitActivePick: () => {
        const target = activeTarget();
        if (!target) return "none";
        const result = latest.current.picker.commitReferencePick();
        if (result.status === "rejected") return "rejected";
        if (result.status === "committed") latest.current.setReferenceTargetValue(target, result.value);
        return "committed";
      },
      cancelActivePick: () => {
        setActiveReferenceTarget(null);
        if (activeTarget()) latest.current.picker.cancelReferencePick({reselectObject: false});
      },
    };
  }, [pickId]);

  const picking = useSyncExternalStore(picker.subscribe, () => picker.snapshot().referencePick?.targetId.startsWith(`${pickId}:`) ?? false);
  const activeReferenceTargetValue = activeReferenceTarget && activeReferenceTarget !== "applyRange"
    ? getReferenceTargetValue(activeReferenceTarget)
    : "";
  const activeReferenceHighlightSource = useMemo<WorkbookConditionalFormatReferenceDraft | null>(() => {
    if (!formMode || !activeReferenceTarget) return null;
    if (activeReferenceTarget === "applyRange") return {target: "applyRange", ranges: parsedRanges ?? []};
    return {target: "formulaInput", input: activeReferenceTargetValue};
  }, [activeReferenceTarget, activeReferenceTargetValue, formMode, parsedRanges]);

  useEffect(() => {
    conditionalFormatSession.setReferenceHighlight(activeReferenceHighlightSource);
  }, [activeReferenceHighlightSource, conditionalFormatSession]);
  useEffect(() => () => {
    conditionalFormatSession.setReferenceHighlight(null);
  }, [conditionalFormatSession]);

  return useMemo(() => ({...editing, picking}), [editing, picking]);
}
