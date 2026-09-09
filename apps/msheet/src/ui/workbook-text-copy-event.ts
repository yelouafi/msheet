import {encodeLegacyWorkbookClipboard, LEGACY_WORKBOOK_CLIPBOARD_MIME, encodeWorkbookClipboardDocument, WORKBOOK_DOCUMENT_CLIPBOARD_MIME} from "@msheet/msheet-format/clipboard";
import type { WorkbookInteractionController } from "@msheet/interaction";
import {rememberWorkbookClipboardTransfer, WORKBOOK_CAPTURE_MIME} from "./workbook-clipboard-transfer";

interface TextCopyEvent {
  readonly defaultPrevented: boolean;
  readonly clipboardData: Pick<DataTransfer, "setData"> | null;
  preventDefault(): void;
}

/** Browser clipboard writes stay in the host. Native editor text copy remains
 * available; an unavailable grid result lets the host present its reason. */
export function handleWorkbookTextCopyEvent(event: TextCopyEvent, controller: WorkbookInteractionController,
  surface: "grid" | "cell" | "formulaBar") {
  return handleWorkbookClipboardWriteEvent(event, controller, surface, "copy");
}

export function handleWorkbookTextCutEvent(event: TextCopyEvent, controller: WorkbookInteractionController,
  surface: "grid" | "cell" | "formulaBar") {
  return handleWorkbookClipboardWriteEvent(event, controller, surface, "cut");
}

function handleWorkbookClipboardWriteEvent(event: TextCopyEvent, controller: WorkbookInteractionController,
  surface: "grid" | "cell" | "formulaBar", mode: "copy" | "cut") {
  if (event.defaultPrevented || !event.clipboardData) return null;
  const result = mode === "cut" ? controller.handleCutRange(surface) : controller.handleCopyRange(surface);
  if (result?.status === "copied" || result?.status === "cut") {
    event.clipboardData.setData("text/plain", result.text);
    event.clipboardData.setData(WORKBOOK_CAPTURE_MIME, rememberWorkbookClipboardTransfer(controller, result.clipboard, result.text));
    const documents = controller.exportClipboardDocuments();
    const portable = encodeWorkbookClipboardDocument(documents, result.text);
    if (portable) event.clipboardData.setData(WORKBOOK_DOCUMENT_CLIPBOARD_MIME, portable);
    const legacy = encodeLegacyWorkbookClipboard(documents, result.text);
    if (legacy) event.clipboardData.setData(LEGACY_WORKBOOK_CLIPBOARD_MIME, legacy);
    event.preventDefault();
  }
  return result;
}
