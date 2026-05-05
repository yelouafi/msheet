import { useSpreadsheetStore } from "../store/spreadsheet-store";

export type ClipboardOverlayStoreBridge = Pick<
  ReturnType<typeof useSpreadsheetStore.getState>,
  "activeSheetId" | "clipboard" | "clipboardMode" | "showClipboardOverlay"
>;

export function useClipboardOverlayStoreBridge(): ClipboardOverlayStoreBridge {
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const clipboard = useSpreadsheetStore((state) => state.clipboard);
  const clipboardMode = useSpreadsheetStore((state) => state.clipboardMode);
  const showClipboardOverlay = useSpreadsheetStore((state) => state.showClipboardOverlay);

  return {
    activeSheetId,
    clipboard,
    clipboardMode,
    showClipboardOverlay,
  };
}
