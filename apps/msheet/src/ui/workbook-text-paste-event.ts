import {decodeLegacyWorkbookClipboard, LEGACY_WORKBOOK_CLIPBOARD_MIME, decodeWorkbookClipboardDocument, WORKBOOK_DOCUMENT_CLIPBOARD_MIME} from "@msheet/msheet-format/clipboard";
import type { WorkbookInteractionController, WorkbookInteractionResult } from "@msheet/interaction";
import {readWorkbookClipboardTransfer, WORKBOOK_CAPTURE_MIME} from "./workbook-clipboard-transfer";

interface TextPasteEvent {
  readonly defaultPrevented: boolean;
  readonly clipboardData: Pick<DataTransfer, "types" | "getData"> | null;
  preventDefault(): void;
}

/** Read browser data and consume only paste intents accepted by interaction.
 * The host observes the returned promise to present command errors. */
export function handleWorkbookTextPasteEvent(event: TextPasteEvent, controller: WorkbookInteractionController,
  surface: "grid" | "cell" | "formulaBar"): Promise<WorkbookInteractionResult> | null {
  if (event.defaultPrevented || !event.clipboardData?.types.includes("text/plain")) return null;
  const text = event.clipboardData.getData("text/plain");
  const captured = event.clipboardData.types.includes(WORKBOOK_CAPTURE_MIME)
    ? readWorkbookClipboardTransfer(controller, event.clipboardData.getData(WORKBOOK_CAPTURE_MIME), text) : undefined;
  const portable = event.clipboardData.types.includes(WORKBOOK_DOCUMENT_CLIPBOARD_MIME)
    ? decodeWorkbookClipboardDocument(event.clipboardData.getData(WORKBOOK_DOCUMENT_CLIPBOARD_MIME), text) : null;
  const legacy = !portable && event.clipboardData.types.includes(LEGACY_WORKBOOK_CLIPBOARD_MIME)
    ? decodeLegacyWorkbookClipboard(event.clipboardData.getData(LEGACY_WORKBOOK_CLIPBOARD_MIME), text) : null;
  const operation = (captured ? controller.handlePasteCaptured(surface, captured) : null)
    ?? (portable || legacy ? controller.handlePasteDocuments(portable ?? legacy, surface) : null)
    ?? controller.handlePasteText(text, surface);
  if (operation) event.preventDefault();
  return operation;
}
