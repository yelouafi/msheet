export type UiFeedbackCode =
  | "calculationFailed"
  | "copied"
  | "cut"
  | "exported"
  | "imported"
  | "importFailed"
  | "hyperlinkBlocked"
  | "nativeOpened"
  | "nativeOpenFailed"
  | "nativeSaved"
  | "pasted"
  | "pasteFailed"
  | "saveFailed"
  | "sheetAdded"
  | "sheetCopied"
  | "sheetDeleted"
  | "sheetHidden"
  | "sheetMoved"
  | "sheetRenamed"
  | "sheetTabColorCleared"
  | "sheetTabColorSet"
  | "sheetUnhidden"
  | "workbookCreated"
  | "xlsxExportFailed"
  | "xlsxOpened"
  | "xlsxOpenedWithWarnings"
  | "xlsxOpenFailed"
  | "xlsxSaved"
  | "xlsxSavedWithWarnings";

export type WorkbookSaveState = "error" | "saved" | "saving";

export interface UiFeedbackEvent {
  code: UiFeedbackCode;
  detail?: string;
  details?: readonly string[];
  id: number;
}

let feedbackId = 0;
let latestFeedback: UiFeedbackEvent | null = null;
let saveState: WorkbookSaveState = "saved";
const feedbackListeners = new Set<() => void>();
const saveStateListeners = new Set<() => void>();

export function publishUiFeedback(
  input: Omit<UiFeedbackEvent, "id">,
): void {
  latestFeedback = { ...input, id: ++feedbackId };
  feedbackListeners.forEach((listener) => listener());
}

export function getLatestUiFeedback(): UiFeedbackEvent | null {
  return latestFeedback;
}

export function subscribeUiFeedback(listener: () => void): () => void {
  feedbackListeners.add(listener);
  return () => feedbackListeners.delete(listener);
}

export function getWorkbookSaveState(): WorkbookSaveState {
  return saveState;
}

export function setWorkbookSaveState(nextState: WorkbookSaveState): void {
  if (saveState === nextState) return;
  saveState = nextState;
  saveStateListeners.forEach((listener) => listener());
}

export function subscribeWorkbookSaveState(listener: () => void): () => void {
  saveStateListeners.add(listener);
  return () => saveStateListeners.delete(listener);
}
