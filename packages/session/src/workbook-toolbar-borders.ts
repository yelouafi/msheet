import { ownData } from "@msheet/core/owned-data";
import { hasBorderEdgesInBounds } from "@msheet/core/borders";
import { getSelectionBounds } from "@msheet/core/selection";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export function getWorkbookToolbarBordersReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId);
  const enabled = !snapshot.editing && (!sheet.protection || sheet.protection.permissions.formatCells);
  return ownData({style: snapshot.borderStyle,
    hasSelectionBorders: hasBorderEdgesInBounds(sheet.borderEdges, getSelectionBounds(snapshot.selection)),
    presets: (["all", "outer", "inner", "horizontal", "vertical", "top", "right", "bottom", "left", "none"] as const)
      .map(preset => ({preset, enabled, command: {kind: "session.borderPreset" as const, preset}})),
  });
}
