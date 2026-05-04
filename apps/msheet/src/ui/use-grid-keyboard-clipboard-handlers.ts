import {
  useCallback,
  type ClipboardEvent as ReactClipboardEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type RefObject,
} from "react";
import type { SpreadsheetClipboardPayload } from "./spreadsheet-ui-session";
import { useGridKeyboardClipboardStoreBridge } from "./use-grid-keyboard-clipboard-store-bridge";

interface UseGridKeyboardClipboardHandlersOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  onCloseContextMenu: () => void;
}

interface ClipboardSelectionData {
  payload: SpreadsheetClipboardPayload | null;
  text: string;
}

function writeClipboardSelection(
  event: ReactClipboardEvent<HTMLDivElement>,
  selectionData: ClipboardSelectionData,
  clipboardMimeType: string,
): void {
  event.clipboardData.setData("text/plain", selectionData.text);

  if (selectionData.payload) {
    event.clipboardData.setData(
      clipboardMimeType,
      JSON.stringify(selectionData.payload),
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
  const clipboardStore = useGridKeyboardClipboardStoreBridge();

  const onKeyDown = useCallback(
    (event: ReactKeyboardEvent<HTMLDivElement>) => {
      if (gridRef.current && event.target instanceof Node && !gridRef.current.contains(event.target)) {
        return;
      }

      onCloseContextMenu();
      if (clipboardStore.handleGridKey({
        key: event.key,
        shift: event.shiftKey,
        meta: event.metaKey,
        ctrl: event.ctrlKey,
        alt: event.altKey,
      })) {
        event.preventDefault();
      }
    },
    [clipboardStore, gridRef, onCloseContextMenu],
  );

  const onCopy = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    onCloseContextMenu();
    const selectionData = clipboardStore.copySelectionForClipboard();
    if (!selectionData) return;

    writeClipboardSelection(event, selectionData, clipboardStore.clipboardMimeType);
    event.preventDefault();
  }, [clipboardStore, onCloseContextMenu]);

  const onCut = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    onCloseContextMenu();
    const selectionData = clipboardStore.cutSelectionForClipboard();
    if (!selectionData) return;

    writeClipboardSelection(event, selectionData, clipboardStore.clipboardMimeType);
    event.preventDefault();
  }, [clipboardStore, onCloseContextMenu]);

  const onPaste = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    onCloseContextMenu();
    const richPayload = event.clipboardData.getData(clipboardStore.clipboardMimeType);
    if (richPayload) {
      try {
        if (clipboardStore.pasteFromClipboardPayload(JSON.parse(richPayload))) {
          event.preventDefault();
          return;
        }
      } catch {
        // Fall back to plain text below.
      }
    }

    const text = event.clipboardData.getData("text/plain");
    if (text !== "" && clipboardStore.pasteText(text)) {
      event.preventDefault();
      return;
    }

    if (clipboardStore.pasteFromInternalClipboard()) {
      event.preventDefault();
    }
  }, [clipboardStore, onCloseContextMenu]);

  return {
    onKeyDown,
    onCopy,
    onCut,
    onPaste,
  };
}
