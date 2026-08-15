import {
  useCallback,
  useEffect,
  useRef,
  type RefObject,
} from "react";
import type { CellCoord } from "./spreadsheet-ui-session";

interface UseCellEditorSelectionSyncOptions {
  activeSheetId: string;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editorSelectionEnd: number;
  editorSelectionStart: number;
  editValue: string;
  inputRef: RefObject<HTMLTextAreaElement | null>;
  setEditorSelection: (
    start: number,
    end: number,
    preserveFormulaAutocomplete?: boolean,
  ) => void;
}

export function useCellEditorSelectionSync({
  activeSheetId,
  editingCell,
  editingSheetId,
  editorSelectionEnd,
  editorSelectionStart,
  editValue,
  inputRef,
  setEditorSelection,
}: UseCellEditorSelectionSyncOptions) {
  const lastKnownSelection = useRef({
    start: editorSelectionStart,
    end: editorSelectionEnd,
  });
  const skipNextSelectionSync = useRef(false);

  useEffect(() => {
    const input = inputRef.current;
    if (
      input
      && editingCell
      && activeSheetId === editingSheetId
      && (
        editorSelectionStart !== lastKnownSelection.current.start
        || editorSelectionEnd !== lastKnownSelection.current.end
      )
    ) {
      if (document.activeElement === input) {
        input.setSelectionRange(editorSelectionStart, editorSelectionEnd);
      }
      lastKnownSelection.current = {
        start: editorSelectionStart,
        end: editorSelectionEnd,
      };
    }
  }, [
    activeSheetId,
    editingCell,
    editingSheetId,
    editorSelectionEnd,
    editorSelectionStart,
    inputRef,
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
    if (!input) return;

    const start = input.selectionStart ?? editValue.length;
    const end = input.selectionEnd ?? start;
    lastKnownSelection.current = { start, end };
    setEditorSelection(start, end, preserveFormulaAutocomplete);
  }, [editValue.length, inputRef, setEditorSelection]);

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
