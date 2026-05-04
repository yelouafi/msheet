import {
  useCallback,
  type ClipboardEvent as ReactClipboardEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type RefObject,
} from "react";
import { getGridClipboardMimeType } from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

interface UseGridKeyboardClipboardHandlersOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  onCloseContextMenu: () => void;
}

function writeClipboardSelection(event: ReactClipboardEvent<HTMLDivElement>): void {
  const nextState = useSpreadsheetStore.getState();
  event.clipboardData.setData("text/plain", nextState.copySelectionAsTSV());

  const payload = nextState.getClipboardPayload();
  if (payload) {
    event.clipboardData.setData(
      getGridClipboardMimeType(),
      JSON.stringify(payload),
    );
  }
}

export function useGridKeyboardClipboardHandlers({
  gridRef,
  onCloseContextMenu,
}: UseGridKeyboardClipboardHandlersOptions): {
  onKeyDown: (event: ReactKeyboardEvent<HTMLDivElement>) => void;
  onCopy: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onCut: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onPaste: (event: ReactClipboardEvent<HTMLDivElement>) => void;
} {
  const onKeyDown = useCallback(
    (event: ReactKeyboardEvent<HTMLDivElement>) => {
      if (gridRef.current && event.target instanceof Node && !gridRef.current.contains(event.target)) {
        return;
      }

      onCloseContextMenu();
      const state = useSpreadsheetStore.getState();
      if (state.handleGridKey({
        key: event.key,
        shift: event.shiftKey,
        meta: event.metaKey,
        ctrl: event.ctrlKey,
        alt: event.altKey,
      })) {
        event.preventDefault();
      }
    },
    [gridRef, onCloseContextMenu],
  );

  const onCopy = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    onCloseContextMenu();
    const state = useSpreadsheetStore.getState();
    if (state.editingCell) return;

    state.copy();
    writeClipboardSelection(event);
    event.preventDefault();
  }, [onCloseContextMenu]);

  const onCut = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    onCloseContextMenu();
    const state = useSpreadsheetStore.getState();
    if (state.editingCell) return;

    state.cut();
    writeClipboardSelection(event);
    event.preventDefault();
  }, [onCloseContextMenu]);

  const onPaste = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    onCloseContextMenu();
    const state = useSpreadsheetStore.getState();
    if (state.editingCell) return;

    const richPayload = event.clipboardData.getData(getGridClipboardMimeType());
    if (richPayload) {
      try {
        state.pasteClipboardPayload(JSON.parse(richPayload));
        event.preventDefault();
        return;
      } catch {
        // Fall back to plain text below.
      }
    }

    const text = event.clipboardData.getData("text/plain");
    if (text !== "") {
      state.pasteText(text);
      event.preventDefault();
      return;
    }

    state.paste();
    event.preventDefault();
  }, [onCloseContextMenu]);

  return {
    onKeyDown,
    onCopy,
    onCut,
    onPaste,
  };
}
