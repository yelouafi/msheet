import { useCallback, type KeyboardEvent as ReactKeyboardEvent } from "react";
import { useEditorKeyboardStoreBridge } from "./use-editor-keyboard-store-bridge";

interface UseCellEditorEventHandlersOptions {
  commitEdit: () => void;
  onEditorBlur: () => void;
  onHandledEditorKey: () => void;
  onUnhandledEditorKey: () => void;
}

export function useCellEditorEventHandlers({
  commitEdit,
  onEditorBlur,
  onHandledEditorKey,
  onUnhandledEditorKey,
}: UseCellEditorEventHandlersOptions): {
  onBlur: () => void;
  onKeyDown: (event: ReactKeyboardEvent<HTMLTextAreaElement>) => void;
} {
  const editorKeyboard = useEditorKeyboardStoreBridge();

  const onKeyDown = useCallback((event: ReactKeyboardEvent<HTMLTextAreaElement>) => {
    if (editorKeyboard.handleFormulaAutocompleteKey(event.key)) {
      onHandledEditorKey();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (editorKeyboard.handleEditorKey({
      key: event.key,
      shift: event.shiftKey,
      meta: event.metaKey,
      ctrl: event.ctrlKey,
      alt: event.altKey,
    }, "cell")) {
      onHandledEditorKey();
      event.preventDefault();
      event.stopPropagation();
      return;
    }

    onUnhandledEditorKey();
  }, [editorKeyboard, onHandledEditorKey, onUnhandledEditorKey]);

  const onBlur = useCallback(() => {
    onEditorBlur();
    setTimeout(() => {
      if (!editorKeyboard.shouldCommitCellEditorBlur()) return;
      commitEdit();
    }, 150);
  }, [commitEdit, editorKeyboard, onEditorBlur]);

  return { onBlur, onKeyDown };
}
