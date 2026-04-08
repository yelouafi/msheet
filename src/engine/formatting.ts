import type { RectBounds } from "./merge-model";
import type { CellFormat } from "./core/types";

export type BorderSide = "top" | "right" | "bottom" | "left";
export type BorderPreset =
  | "all"
  | "outer"
  | "inner"
  | "top"
  | "right"
  | "bottom"
  | "left"
  | "none";

type BorderFormatKey =
  | "borderTop"
  | "borderRight"
  | "borderBottom"
  | "borderLeft";

const BORDER_KEY_BY_SIDE: Record<BorderSide, BorderFormatKey> = {
  top: "borderTop",
  right: "borderRight",
  bottom: "borderBottom",
  left: "borderLeft",
};

export const BORDER_PRESET_OPTIONS: Array<{ value: BorderPreset; label: string }> = [
  { value: "all", label: "All Borders" },
  { value: "outer", label: "Outside Borders" },
  { value: "inner", label: "Inside Borders" },
  { value: "top", label: "Top Border" },
  { value: "right", label: "Right Border" },
  { value: "bottom", label: "Bottom Border" },
  { value: "left", label: "Left Border" },
  { value: "none", label: "No Borders" },
];

export function createBorderFormatPatch(
  sides: Iterable<BorderSide>,
  value: boolean,
): Partial<CellFormat> {
  const patch: Partial<CellFormat> = {};
  for (const side of sides) {
    patch[BORDER_KEY_BY_SIDE[side]] = value;
  }
  return patch;
}

export function hasBorders(format?: CellFormat): boolean {
  return !!(
    format?.borderTop ||
    format?.borderRight ||
    format?.borderBottom ||
    format?.borderLeft
  );
}

export function getBorderSidesForPreset(
  preset: Exclude<BorderPreset, "all" | "none">,
  bounds: RectBounds,
  selectionBounds: RectBounds,
): BorderSide[] {
  switch (preset) {
    case "outer":
      return [
        ...(bounds.topLeft.row === selectionBounds.topLeft.row ? ["top" as const] : []),
        ...(bounds.bottomRight.col === selectionBounds.bottomRight.col ? ["right" as const] : []),
        ...(bounds.bottomRight.row === selectionBounds.bottomRight.row ? ["bottom" as const] : []),
        ...(bounds.topLeft.col === selectionBounds.topLeft.col ? ["left" as const] : []),
      ];
    case "inner":
      return [
        ...(bounds.topLeft.row > selectionBounds.topLeft.row ? ["top" as const] : []),
        ...(bounds.bottomRight.col < selectionBounds.bottomRight.col ? ["right" as const] : []),
        ...(bounds.bottomRight.row < selectionBounds.bottomRight.row ? ["bottom" as const] : []),
        ...(bounds.topLeft.col > selectionBounds.topLeft.col ? ["left" as const] : []),
      ];
    case "top":
      return bounds.topLeft.row === selectionBounds.topLeft.row ? ["top"] : [];
    case "right":
      return bounds.bottomRight.col === selectionBounds.bottomRight.col ? ["right"] : [];
    case "bottom":
      return bounds.bottomRight.row === selectionBounds.bottomRight.row ? ["bottom"] : [];
    case "left":
      return bounds.topLeft.col === selectionBounds.topLeft.col ? ["left"] : [];
  }
}
