import {
  useCallback,
  type ClipboardEvent as ReactClipboardEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type RefObject,
} from "react";
import {
  useGridClipboardCopyStoreBridge,
  type ClipboardSelectionData,
} from "./use-grid-clipboard-copy-store-bridge";
import { useGridClipboardPasteStoreBridge } from "./use-grid-clipboard-paste-store-bridge";
import { useGridKeyboardStoreBridge } from "./use-grid-keyboard-store-bridge";

interface UseGridKeyboardClipboardHandlersOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  onCloseContextMenu: () => void;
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
  const clipboardCopyStore = useGridClipboardCopyStoreBridge();
  const clipboardPasteStore = useGridClipboardPasteStoreBridge();
  const keyboardStore = useGridKeyboardStoreBridge();

  const onKeyDown = useCallback(
    (event: ReactKeyboardEvent<HTMLDivElement>) => {
      if (gridRef.current && event.target instanceof Node && !gridRef.current.contains(event.target)) {
        return;
      }

      onCloseContextMenu();
      if (keyboardStore.handleGridKey({
        key: event.key,
        shift: event.shiftKey,
        meta: event.metaKey,
        ctrl: event.ctrlKey,
        alt: event.altKey,
      })) {
        event.preventDefault();
      }
    },
    [gridRef, keyboardStore, onCloseContextMenu],
  );

  const onCopy = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    onCloseContextMenu();
    const selectionData = clipboardCopyStore.copySelectionForClipboard();
    if (!selectionData) return;

    writeClipboardSelection(event, selectionData, clipboardCopyStore.clipboardMimeType);
    event.preventDefault();
  }, [clipboardCopyStore, onCloseContextMenu]);

  const onCut = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    onCloseContextMenu();
    const selectionData = clipboardCopyStore.cutSelectionForClipboard();
    if (!selectionData) return;

    writeClipboardSelection(event, selectionData, clipboardCopyStore.clipboardMimeType);
    event.preventDefault();
  }, [clipboardCopyStore, onCloseContextMenu]);

  const onPaste = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    onCloseContextMenu();
    const richPayload = event.clipboardData.getData(clipboardCopyStore.clipboardMimeType);
    if (richPayload) {
      try {
        if (clipboardPasteStore.pasteFromClipboardPayload(JSON.parse(richPayload))) {
          event.preventDefault();
          return;
        }
      } catch {
        // Fall back to plain text below.
      }
    }

    const text = event.clipboardData.getData("text/plain");
    if (text !== "" && clipboardPasteStore.pasteText(text)) {
      event.preventDefault();
      return;
    }

    if (clipboardPasteStore.pasteFromInternalClipboard()) {
      event.preventDefault();
    }
  }, [clipboardCopyStore, clipboardPasteStore, onCloseContextMenu]);

  return {
    onKeyDown,
    onCopy,
    onCut,
    onPaste,
  };
}
