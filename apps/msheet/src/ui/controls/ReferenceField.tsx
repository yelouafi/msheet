import {useCallback, type Ref} from "react";
import {ReferenceSelector, type ReferenceSelectorProps} from "../ReferenceSelector";
import {useUiStrings} from "../kit/ui-language";
import type {ReferencePickField} from "./use-reference-pick-field";

export type ReferenceFieldProps = Omit<ReferenceSelectorProps, "picking" | "onPick" | "onCancelPicking" | "onValueChange"> & {
  /** From `useReferencePickField`, called by the component that owns the field's draft. */
  pick: ReferencePickField;
  /** The field's draft; while picking the field shows the live projection instead. */
  value: string;
  onValueChange(value: string, input: HTMLInputElement): void;
  inputRef?: Ref<HTMLInputElement>;
};

/**
 * A range or formula field that picks from the grid through the session's pick API (docs/ui-shell.md,
 * "ReferenceField"). The pick button begins and commits; Enter commits and Escape cancels wherever focus is; typing
 * ends the pick and edits the text instead.
 */
export function ReferenceField({pick, value, errorMessage, invalid, readOnly, inputRef, onValueChange, onSelect, onKeyUp, onMouseUp, ...props}: ReferenceFieldProps) {
  const {t} = useUiStrings();
  const {inputRef: pickRef, rememberCaret} = pick;
  const ref = useCallback((node: HTMLInputElement | null) => {
    pickRef(node);
    if (typeof inputRef === "function") inputRef(node);
    else if (inputRef) inputRef.current = node;
  }, [pickRef, inputRef]);
  const error = pick.error === "crossSheet" ? t("referenceField.ownerSheetOnly") : errorMessage;
  return <ReferenceSelector {...props} ref={ref} picking={pick.picking} value={pick.picking ? pick.preview ?? value : value}
    readOnly={readOnly} errorMessage={error} invalid={Boolean(invalid || pick.error)}
    onPick={pick.toggle} onCancelPicking={() => pick.cancel()}
    onSelect={event => {rememberCaret(event.currentTarget); onSelect?.(event);}}
    onKeyUp={event => {rememberCaret(event.currentTarget); onKeyUp?.(event);}}
    onMouseUp={event => {rememberCaret(event.currentTarget); onMouseUp?.(event);}}
    onValueChange={(next, input) => {
      // Typing takes over from the grid: the pick ends and the typed text is the field's draft.
      if (pick.picking) pick.cancel({restoreFocus: false});
      onValueChange(next, input); rememberCaret(input);
    }} />;
}
