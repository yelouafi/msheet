import { useCallback, useEffect, useRef, type KeyboardEvent as ReactKeyboardEvent } from "react";
import type { EditorKeyboardActions } from "./spreadsheet-editor-actions";

interface UseCellEditorEventHandlersOptions {
  commitEdit: () => boolean;
  keyboardActions: EditorKeyboardActions;
  onEditorBlur: () => void;
  onHandledEditorKey: () => void;
  onReturnFocusToGrid: (restoreFrom?: HTMLElement | null) => void;
  onUnhandledEditorKey: () => void;
}

export function useCellEditorEventHandlers({
  commitEdit,
  keyboardActions,
  onEditorBlur,
  onHandledEditorKey,
  onReturnFocusToGrid,
  onUnhandledEditorKey,
}: UseCellEditorEventHandlersOptions): {
  onBlur: () => void;
  onKeyDown: (event: ReactKeyboardEvent<HTMLTextAreaElement>) => void;
} {
  const blurCommitTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  useEffect(() => () => {
    if (blurCommitTimerRef.current !== null) {
      clearTimeout(blurCommitTimerRef.current);
    }
  }, []);

  const onKeyDown = useCallback((event: ReactKeyboardEvent<HTMLTextAreaElement>) => {
    if (keyboardActions.handleFormulaAssistKey(event.key)) {
      onHandledEditorKey();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (keyboardActions.handleEditorKey({
      key: event.key,
      shift: event.shiftKey,
      meta: event.metaKey,
      ctrl: event.ctrlKey,
      alt: event.altKey,
    }, "cell")) {
      onHandledEditorKey();
      const commitRejected = keyboardActions.isEditingCell();
      if (
        !commitRejected
        && (
          event.key === "Escape"
          || event.key === "Tab"
          || (
          event.key === "Enter"
          && !event.altKey
          && !event.ctrlKey
          && !event.metaKey
          )
        )
      ) {
        onReturnFocusToGrid(event.currentTarget);
      }
      event.preventDefault();
      event.stopPropagation();
      return;
    }

    onUnhandledEditorKey();
  }, [keyboardActions, onHandledEditorKey, onReturnFocusToGrid, onUnhandledEditorKey]);

  const onBlur = useCallback(() => {
    onEditorBlur();
    if (blurCommitTimerRef.current !== null) {
      clearTimeout(blurCommitTimerRef.current);
    }
    blurCommitTimerRef.current = setTimeout(() => {
      blurCommitTimerRef.current = null;
      if (!keyboardActions.shouldCommitCellEditorBlur()) return;
      commitEdit();
    }, 150);
  }, [commitEdit, keyboardActions, onEditorBlur]);

  return { onBlur, onKeyDown };
}
