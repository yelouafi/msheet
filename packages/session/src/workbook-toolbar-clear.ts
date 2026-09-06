import { ownData } from "@msheet/core/owned-data";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export function getWorkbookToolbarClearReadModel(snapshot: WorkbookSessionSnapshot) {
  const protection = snapshot.workbook.sheet(snapshot.activeSheetId).protection;
  const enabled = !snapshot.editing;
  const options = (["content", "formatting", "all"] as const).map(mode => ({id: mode,
    enabled: enabled && (mode === "content" || !protection || protection.permissions.formatCells),
    command: {kind: "session.clearSelection" as const, mode},
  }));
  return ownData({enabled, options, primary: options[1]});
}
