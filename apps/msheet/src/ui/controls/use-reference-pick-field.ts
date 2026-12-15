import {useCallback, useContext, useEffect, useMemo, useRef, useSyncExternalStore} from "react";
import {FocusScopeDepth} from "../kit/use-focus-scope";
import {BLOCKING_DIALOG_SELECTOR} from "../kit/ModalDialog";
import {resolveReferencePickKey} from "@msheet/interaction";
import {getWorkbookReferencePickReadModel, type WorkbookReferencePickCommitResult, type WorkbookReferencePickMode,
  type WorkbookReferencePickSheetPolicy, type WorkbookReferencePickStyle, type WorkbookSession} from "../spreadsheet-ui-session";

const REFERENCE_PICK_GESTURE_EVENT = "msheet:reference-pick-gesture";

/** The grid calls this when a pointer begins selecting cells (its hit test found a cell, header or table selection),
 * before the selection changes: the focused reference field starts its pick from the selection before the gesture. */
export function announceReferencePickGesture(grid: Element): void {
  grid.dispatchEvent(new CustomEvent(REFERENCE_PICK_GESTURE_EVENT, {bubbles: true}));
}

/** The session's one reference-pick API (docs/ui-shell.md, "ReferenceField"). */
export type ReferencePicker = Pick<WorkbookSession, "subscribe" | "snapshot" | "beginReferencePick" | "commitReferencePick"
  | "cancelReferencePick" | "markReferencePickGesture">;
export type ReferencePickCommit = Extract<WorkbookReferencePickCommitResult, {status: "committed"}>;

export interface ReferencePickFieldOptions {
  picker: ReferencePicker;
  /** Unique among the fields that can pick at the same time. */
  targetId: string;
  mode: WorkbookReferencePickMode;
  allowMultiple: boolean;
  sheetPolicy: WorkbookReferencePickSheetPolicy;
  ownerSheetId: string;
  /** Range mode only: `absolute` picks the defined-name form (`='Sheet1'!$A$1`). */
  style?: WorkbookReferencePickStyle;
  axes?: "whole";
  /** The picked reference: `result.value` is the field's new text. The field may commit it asynchronously. */
  onCommit(result: ReferencePickCommit): void;
  /**
   * False while a surface above the field's own owns the keyboard (the command finder). Without it, a field outside any
   * focus scope yields to any open dialog.
   */
  isTopmost?(): boolean;
}

export interface ReferencePickField {
  readonly targetId: string;
  readonly picking: boolean;
  /** While picking: the text the live selection would commit, or null until the selection moves. */
  readonly preview: string | null;
  readonly error: "crossSheet" | null;
  begin(): void;
  commit(): void;
  /** Typing into a picking field ends the pick and keeps focus where it is (`restoreFocus: false`). */
  cancel(options?: {restoreFocus?: boolean}): void;
  toggle(): void;
  /** Callback ref for the field's input: caret memory and focus restore survive the input remounting. */
  inputRef(node: HTMLInputElement | null): void;
  rememberCaret(input: HTMLInputElement): void;
}

/**
 * Grid picking for one field: begins and ends the session pick, remembers the caret a formula reference is inserted
 * at, and returns focus to the field when the pick ends. Enter and Escape are interaction's (`resolveReferencePickKey`);
 * this hook only carries out the intent for its own field. Keep it in the component that owns the field's draft, so a
 * field that remounts while picking (a collapsed dialog) keeps its pick; unmounting the owner cancels the pick.
 */
export function useReferencePickField(options: ReferencePickFieldOptions): ReferencePickField {
  const {picker, targetId} = options;
  const latest = useRef(options);
  latest.current = options;
  // A field inside a focus scope (a modal) asks that scope (`isTopmost`); a field outside any (an inspector panel) gives
  // its keys and grid gestures to any dialog opened above it, such as the command finder.
  const scoped = useRef(false);
  scoped.current = useContext(FocusScopeDepth) > 0;
  const isTopmost = () => latest.current.isTopmost ? latest.current.isTopmost() : scoped.current || !document.querySelector(BLOCKING_DIALOG_SELECTOR);
  const snapshot = useSyncExternalStore(picker.subscribe, picker.snapshot);
  const model = snapshot.referencePick?.targetId === targetId ? getWorkbookReferencePickReadModel(snapshot) : null;
  const input = useRef<HTMLInputElement | null>(null);
  const caret = useRef<{start: number; end: number} | null>(null);
  // When a pick ends the field's input takes focus with its caret (Excel's RefEdit), even if it remounted meanwhile.
  const restoreFocus = useCallback((range = caret.current) => requestAnimationFrame(() => {
    const field = input.current;
    if (!field?.isConnected) return;
    field.focus();
    if (range) field.setSelectionRange(Math.min(range.start, field.value.length), Math.min(range.end, field.value.length));
  }), []);
  const field = useMemo(() => {
    const active = () => latest.current.picker.snapshot().referencePick?.targetId === targetId;
    const begin = () => {
      const {picker, mode, allowMultiple, sheetPolicy, ownerSheetId, style, axes} = latest.current, element = input.current;
      const value = element?.value ?? "", clamp = (index: number | null | undefined) => Math.min(index ?? value.length, value.length);
      const selection = caret.current ?? {start: clamp(element?.selectionStart), end: clamp(element?.selectionEnd)};
      picker.beginReferencePick({targetId, mode, allowMultiple, sheetPolicy, ownerSheetId, ...(style ? {style} : {}), ...(axes ? {axes} : {}),
        ...(mode === "formula" ? {input: {value, selectionStart: clamp(selection.start), selectionEnd: clamp(selection.end)}} : {})});
    };
    const commit = () => {
      if (!active()) return;
      const result = latest.current.picker.commitReferencePick();
      if (result.status === "rejected") return;
      if (result.status === "committed") {
        caret.current = {start: result.cursor, end: result.cursor};
        latest.current.onCommit(result);
      }
      restoreFocus();
    };
    const cancel = (options?: {restoreFocus?: boolean}) => {
      if (!active()) return;
      latest.current.picker.cancelReferencePick();
      if (options?.restoreFocus !== false) restoreFocus();
    };
    return {begin, commit, cancel, toggle: () => {if (active()) commit(); else begin();},
      inputRef: (node: HTMLInputElement | null) => {if (node) input.current = node;},
      rememberCaret: (element: HTMLInputElement) => {
        caret.current = {start: element.selectionStart ?? element.value.length, end: element.selectionEnd ?? element.value.length};
      }};
  }, [targetId, restoreFocus]);

  const picking = model !== null;
  useEffect(() => {
    if (!picking) return undefined;
    const handleKeyDown = (event: KeyboardEvent) => {
      // keyCode 229: an IME is composing (the grid and the command finder ignore it too).
      if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || !isTopmost()) return;
      const intent = resolveReferencePickKey(latest.current.picker.snapshot(), {key: event.key, code: event.code, shift: event.shiftKey,
        ctrl: event.ctrlKey, meta: event.metaKey, alt: event.altKey, composing: event.isComposing});
      if (intent?.targetId !== targetId) return;
      // Enter in another text control (the Name Box selecting a range to pick) stays that control's.
      const target = event.target;
      if (intent.kind === "commitReferencePick" && target !== input.current && target instanceof HTMLElement
        && (target.isContentEditable || target instanceof HTMLTextAreaElement || target instanceof HTMLSelectElement
          || target instanceof HTMLInputElement && !["button", "checkbox", "radio", "submit"].includes(target.type))) return;
      // Observed before any surface or grid handler: the pick ranks above closing the top surface and grid keys.
      event.preventDefault();
      event.stopPropagation();
      if (intent.kind === "commitReferencePick") field.commit(); else field.cancel();
    };
    document.addEventListener("keydown", handleKeyDown, true);
    return () => document.removeEventListener("keydown", handleKeyDown, true);
  }, [picking, targetId, field]);
  // Excel's RefEdit: while the field has focus, a cell-selection gesture on the grid starts the pick. The grid announces
  // the gesture (`announceReferencePickGesture`) after its own hit test and before it moves the selection, so the pick
  // captures the selection from before the click, and grid controls (filter buttons, scrollbars, resize handles) never
  // start one. Focus alone changes nothing; keyboard selection does not start a pick. A gesture during the field's pick
  // picks the cells it ends on even when they are the ones selected before the pick.
  useEffect(() => {
    const handleGesture = () => {
      const {picker} = latest.current, element = input.current;
      if (picker.snapshot().referencePick?.targetId === targetId) {picker.markReferencePickGesture(); return;}
      if (!element || document.activeElement !== element || element.readOnly || element.disabled
        || !isTopmost()) return;
      field.rememberCaret(element);
      field.begin();
      picker.markReferencePickGesture();
    };
    document.addEventListener(REFERENCE_PICK_GESTURE_EVENT, handleGesture);
    return () => document.removeEventListener(REFERENCE_PICK_GESTURE_EVENT, handleGesture);
  }, [targetId, field]);
  // Nothing commits on unmount. StrictMode re-runs effects synchronously, so the check waits for a microtask.
  const mounted = useRef(false);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
      const {picker} = latest.current;
      queueMicrotask(() => {
        if (mounted.current) return;
        try {if (picker.snapshot().referencePick?.targetId === targetId) picker.cancelReferencePick({reselectObject: false});}
        catch {/* The host may already have disposed its session. */}
      });
    };
  }, [targetId]);

  return {targetId, picking, preview: model?.projection?.value ?? null, error: model?.error ?? null, ...field};
}
