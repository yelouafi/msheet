import {getWorkbookToolbarSheetViewReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookGridView} from "./spreadsheet-ui-renderer";
import type {WorkbookInteractionResult} from "@msheet/interaction";

/** Shared app orchestration for the session preparation and renderer preference. */
export async function toggleWorkbookSplit(session: WorkbookSession, view: WorkbookGridView, axis: "horizontal" | "vertical",
  isCurrent: () => boolean, onOutcome: (result: WorkbookInteractionResult) => void): Promise<boolean> {
  const snapshot = session.snapshot(), split = getWorkbookToolbarSheetViewReadModel(snapshot).split;
  if (!isCurrent() || !split.enabled) return false;
  const id = snapshot.activeSheetId, key = axis === "horizontal" ? "horizontalRatio" : "verticalRatio";
  const ratio = view.snapshot().splitPreference[key] === null ? 0.5 : null;
  if (split.prepareCommand) {
    const result = await session.execute(split.prepareCommand);
    if (!isCurrent()) return false;
    onOutcome(result); if (result.status === "rejected") return false;
  }
  if (!isCurrent() || session.snapshot().activeSheetId !== id || getWorkbookToolbarSheetViewReadModel(session.snapshot()).split.prepareCommand) return false;
  view.setSplitRatio(id, axis, ratio);
  return true;
}
