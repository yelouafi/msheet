import type {WorkbookInteractionController} from "@msheet/interaction";
import type {WorkbookClipboardReadModel} from "./spreadsheet-ui-session";

/** Browser transport marker for the current in-process capture. Plain text alone
 * never identifies rich content. External rich payload serialization is separate. */
export const WORKBOOK_CAPTURE_MIME = "application/x-msheet-capture";
const transfers = new WeakMap<WorkbookInteractionController, {marker: string; text: string; clipboard: WorkbookClipboardReadModel}>();
export function rememberWorkbookClipboardTransfer(controller: WorkbookInteractionController, clipboard: WorkbookClipboardReadModel, text: string) {
  const marker = crypto.randomUUID();
  transfers.set(controller, {marker, text, clipboard});
  return marker;
}
export function readWorkbookClipboardTransfer(controller: WorkbookInteractionController, marker: string, text: string) {
  const transfer = transfers.get(controller);
  return transfer?.marker === marker && transfer.text === text ? transfer.clipboard : undefined;
}
