import {
  useCallback,
  useEffect,
  useRef,
  type RefObject,
} from "react";
import type { CellCoord } from "./spreadsheet-ui-session";

interface UseFormulaBarSelectionSyncOptions {
  editingCell: CellCoord | null;
  editorSelectionEnd: number;
  editorSelectionStart: number;
  editValue: string;
  inputRef: RefObject<HTMLTextAreaElement | null>;
  isCrossSheet: boolean;
  setEditorSelection: (
    start: number,
    end: number,
    preserveFormulaAutocomplete?: boolean,
  ) => void;
}

export function useFormulaBarSelectionSync({
  editingCell,
  editorSelectionEnd,
  editorSelectionStart,
  editValue,
  inputRef,
  isCrossSheet,
  setEditorSelection,
}: UseFormulaBarSelectionSyncOptions) {
  const lastKnownSelection = useRef({
    start: editorSelectionStart,
    end: editorSelectionEnd,
  });
  const skipNextSelectionSync = useRef(false);

  useEffect(() => {
    if (isCrossSheet && inputRef.current) {
      inputRef.current.focus();
    }
  }, [inputRef, isCrossSheet]);

  useEffect(() => {
    const input = inputRef.current;
    if (
      input
      && editingCell
      && (
        editorSelectionStart !== lastKnownSelection.current.start
        || editorSelectionEnd !== lastKnownSelection.current.end
      )
    ) {
      if (isCrossSheet || document.activeElement === input) {
        input.focus();
        input.setSelectionRange(editorSelectionStart, editorSelectionEnd);
      }
      lastKnownSelection.current = {
        start: editorSelectionStart,
        end: editorSelectionEnd,
      };
    }
  }, [
    editingCell,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    inputRef,
    isCrossSheet,
  ]);

  const markHandledEditorKey = useCallback(() => {
    skipNextSelectionSync.current = true;
  }, []);

  const markUnhandledEditorKey = useCallback(() => {
    skipNextSelectionSync.current = false;
  }, []);

  const syncSelectionToStore = useCallback((preserveFormulaAutocomplete: boolean = false) => {
    if (skipNextSelectionSync.current) {
      skipNextSelectionSync.current = false;
      return;
    }

    const input = inputRef.current;
    if (!input || !editingCell) return;

    const start = input.selectionStart ?? editValue.length;
    const end = input.selectionEnd ?? start;
    lastKnownSelection.current = { start, end };
    setEditorSelection(start, end, preserveFormulaAutocomplete);
  }, [editingCell, editValue.length, inputRef, setEditorSelection]);

  const applySelectionFromStore = useCallback(() => {
    const input = inputRef.current;
    if (!input) return;

    input.setSelectionRange(editorSelectionStart, editorSelectionEnd);
    lastKnownSelection.current = {
      start: editorSelectionStart,
      end: editorSelectionEnd,
    };
  }, [editorSelectionEnd, editorSelectionStart, inputRef]);

  return {
    applySelectionFromStore,
    markHandledEditorKey,
    markUnhandledEditorKey,
    syncSelectionToStore,
  };
}
