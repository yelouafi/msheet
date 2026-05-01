import { parseKey } from "@msheet/core/cell-address";
import {
  cloneBorderEdges,
  createBorderEdgeKey,
  createBorderStyle,
  getBorderContributionForOwner,
  getBorderEdgeOwnerForSide,
  getBorderEdgeRefsForSide,
  withBorderEdgeContribution,
  type BorderPreset,
  type BorderSide,
} from "@msheet/core/borders";
import type {
  BorderLineStyle,
  BorderStyle,
  Worksheet,
} from "@msheet/core/types";
import { getMergeBounds } from "./merge-model";

export * from "@msheet/core/borders";

export const BORDER_STROKE_OPTIONS: Array<{
  value: string;
  label: string;
  width: number;
  lineStyle: BorderLineStyle;
}> = [
  { value: "thin", label: "Thin", width: 1, lineStyle: "solid" },
  { value: "medium", label: "Medium", width: 2, lineStyle: "solid" },
  { value: "thick", label: "Thick", width: 3, lineStyle: "solid" },
  { value: "dotted", label: "Dotted", width: 1, lineStyle: "dotted" },
  { value: "dashed", label: "Dashed", width: 1, lineStyle: "dashed" },
  { value: "double", label: "Double", width: 3, lineStyle: "double" },
];

export const BORDER_PRESET_OPTIONS: Array<{ value: BorderPreset; label: string }> = [
  { value: "all", label: "All Borders" },
  { value: "inner", label: "Inside Borders" },
  { value: "horizontal", label: "Inner Horizontal Borders" },
  { value: "vertical", label: "Inner Vertical Borders" },
  { value: "outer", label: "Outside Borders" },
  { value: "left", label: "Left Border" },
  { value: "top", label: "Top Border" },
  { value: "bottom", label: "Bottom Border" },
  { value: "right", label: "Right Border" },
  { value: "none", label: "No Borders" },
];

type LegacyBorderFormat = {
  borderTop?: boolean;
  borderRight?: boolean;
  borderBottom?: boolean;
  borderLeft?: boolean;
  borderTopColor?: string;
  borderRightColor?: string;
  borderBottomColor?: string;
  borderLeftColor?: string;
  borderTopWidth?: number;
  borderRightWidth?: number;
  borderBottomWidth?: number;
  borderLeftWidth?: number;
  borderColor?: string;
  borderWidth?: number;
} & Record<string, unknown>;

function getLegacyBorderStyle(
  format: LegacyBorderFormat,
  side: BorderSide,
): BorderStyle {
  const color =
    (side === "top"
      ? format.borderTopColor
      : side === "right"
        ? format.borderRightColor
        : side === "bottom"
          ? format.borderBottomColor
          : format.borderLeftColor) ?? format.borderColor;
  const width =
    (side === "top"
      ? format.borderTopWidth
      : side === "right"
        ? format.borderRightWidth
        : side === "bottom"
          ? format.borderBottomWidth
          : format.borderLeftWidth) ?? format.borderWidth;
  return createBorderStyle({ color, width });
}

function deleteLegacyBorderFields(format: LegacyBorderFormat): void {
  delete format.borderTop;
  delete format.borderRight;
  delete format.borderBottom;
  delete format.borderLeft;
  delete format.borderTopColor;
  delete format.borderRightColor;
  delete format.borderBottomColor;
  delete format.borderLeftColor;
  delete format.borderTopWidth;
  delete format.borderRightWidth;
  delete format.borderBottomWidth;
  delete format.borderLeftWidth;
  delete format.borderColor;
  delete format.borderWidth;
}

export function migrateLegacyBorders(sheet: Worksheet): void {
  const normalizedEdges = cloneBorderEdges(sheet.borderEdges);

  for (const [cellAddress, cell] of Object.entries(sheet.cells)) {
    const format = cell.format as LegacyBorderFormat | undefined;
    if (!format) continue;

    const bounds = getMergeBounds(sheet, parseKey(cellAddress));
    const sides: BorderSide[] = [];
    if (format.borderTop) sides.push("top");
    if (format.borderRight) sides.push("right");
    if (format.borderBottom) sides.push("bottom");
    if (format.borderLeft) sides.push("left");

    for (const side of sides) {
      for (const edge of getBorderEdgeRefsForSide(side, bounds)) {
        const edgeKey = createBorderEdgeKey(edge.axis, edge.line, edge.offset);
        const owner = getBorderEdgeOwnerForSide(side);
        if (getBorderContributionForOwner(normalizedEdges[edgeKey], owner)) continue;
        normalizedEdges[edgeKey] = withBorderEdgeContribution(
          normalizedEdges[edgeKey],
          owner,
          getLegacyBorderStyle(format, side),
          0,
        ) ?? {};
      }
    }

    deleteLegacyBorderFields(format);
    if (Object.keys(format).length === 0) {
      delete cell.format;
    }
  }

  sheet.borderEdges = normalizedEdges;
}
