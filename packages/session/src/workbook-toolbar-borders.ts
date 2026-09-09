import { ownData } from "@msheet/core/owned-data";
import { hasBorderEdgesInBounds } from "@msheet/core/borders";
import { getSelectionBounds } from "@msheet/core/selection";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export function getWorkbookToolbarBordersReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId);
  const enabled = !snapshot.editing && (!sheet.protection || sheet.protection.permissions.formatCells);
  const strokes = [
    {id: "thin", width: 1, lineStyle: "solid"}, {id: "medium", width: 2, lineStyle: "solid"},
    {id: "thick", width: 3, lineStyle: "solid"}, {id: "dotted", width: 1, lineStyle: "dotted"},
    {id: "dashed", width: 1, lineStyle: "dashed"}, {id: "double", width: 3, lineStyle: "double"},
  ] as const;
  return ownData({style: snapshot.borderStyle, enabled,
    strokes: strokes.map(stroke => ({id: stroke.id, enabled, active: snapshot.borderStyle.width === stroke.width && snapshot.borderStyle.lineStyle === stroke.lineStyle,
      style: {width: stroke.width, lineStyle: stroke.lineStyle}})),
    hasSelectionBorders: hasBorderEdgesInBounds(sheet.borderEdges, getSelectionBounds(snapshot.selection)),
    presets: (["all", "outer", "inner", "horizontal", "vertical", "top", "right", "bottom", "left", "none"] as const)
      .map(preset => ({preset, enabled, command: {kind: "session.borderPreset" as const, preset}})),
  });
}
