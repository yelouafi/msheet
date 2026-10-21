import {normalizeColorSpec, type ColorSpec} from "@msheet/color";
import { normalizeBounds, type RectBounds } from "./bounds";
import type {
  BorderContribution,
  BorderEdge,
  BorderLineStyle,
  BorderStyle,
  CellCoord,
  MergeRegion,
} from "./types";

export type BorderSide = "top" | "right" | "bottom" | "left";
export type BorderAxis = "horizontal" | "vertical";
export type BorderEdgeOwner = "start" | "end";

export interface BorderEdgeRef {
  axis: BorderAxis;
  line: number;
  offset: number;
}

export type BorderPreset =
  | "all"
  | "outer"
  | "inner"
  | "horizontal"
  | "vertical"
  | "top"
  | "right"
  | "bottom"
  | "left"
  | "none";

export const DEFAULT_BORDER_COLOR = "#111827";
export const DEFAULT_BORDER_WIDTH = 1;
export const DEFAULT_BORDER_LINE_STYLE: BorderLineStyle = "solid";

export function normalizeBorderColor(color: ColorSpec | undefined): ColorSpec {
  return color === undefined || color === "" ? DEFAULT_BORDER_COLOR : normalizeColorSpec(color);
}

export function normalizeBorderWidth(width: number | undefined): number {
  if (width === undefined || !Number.isFinite(width)) return DEFAULT_BORDER_WIDTH;
  return Math.max(1, Math.round(width));
}

export function normalizeBorderLineStyle(
  lineStyle: BorderLineStyle | undefined,
): BorderLineStyle {
  switch (lineStyle) {
    case "dotted":
    case "dashed":
    case "double":
      return lineStyle;
    default:
      return DEFAULT_BORDER_LINE_STYLE;
  }
}

export function createBorderStyle(
  style?: Partial<BorderStyle>,
): BorderStyle {
  return {
    color: normalizeBorderColor(style?.color),
    width: normalizeBorderWidth(style?.width),
    lineStyle: normalizeBorderLineStyle(style?.lineStyle),
  };
}

export function cloneBorderEdges(
  borderEdges: Record<string, BorderEdge | BorderStyle> | undefined,
): Record<string, BorderEdge> {
  const cloned: Record<string, BorderEdge> = {};
  for (const [key, edge] of Object.entries(borderEdges ?? {})) {
    const normalized = normalizeBorderEdge(edge);
    if (!normalized.start && !normalized.end) continue;
    cloned[key] = normalized;
  }
  return cloned;
}

export function cloneBorderContribution(
  contribution: BorderContribution | undefined,
): BorderContribution | undefined {
  if (!contribution) return undefined;
  return {
    style: createBorderStyle(contribution.style),
    order: Number.isFinite(contribution.order) ? contribution.order : 0,
  };
}

export function cloneBorderEdge(
  edge: BorderEdge | BorderStyle | undefined,
): BorderEdge {
  const normalized = normalizeBorderEdge(edge);
  return {
    start: cloneBorderContribution(normalized.start),
    end: cloneBorderContribution(normalized.end),
  };
}

export function createBorderEdgeKey(
  axis: BorderAxis,
  line: number,
  offset: number,
): string {
  return `${axis === "horizontal" ? "h" : "v"}:${line}:${offset}`;
}

export function parseBorderEdgeKey(key: string): BorderEdgeRef | null {
  const [axisToken, lineText, offsetText] = key.split(":");
  if ((axisToken !== "h" && axisToken !== "v") || lineText === undefined || offsetText === undefined) {
    return null;
  }

  const line = Number.parseInt(lineText, 10);
  const offset = Number.parseInt(offsetText, 10);
  if (!Number.isFinite(line) || !Number.isFinite(offset)) return null;

  return {
    axis: axisToken === "h" ? "horizontal" : "vertical",
    line,
    offset,
  };
}

function isLegacyBorderStyle(edge: BorderEdge | BorderStyle | undefined): edge is BorderStyle {
  return !!edge && "color" in edge;
}

export function normalizeBorderContribution(
  contribution: BorderContribution | BorderStyle | undefined,
  fallbackOrder: number = 0,
): BorderContribution | undefined {
  if (!contribution) return undefined;

  if ("style" in contribution) {
    return {
      style: createBorderStyle(contribution.style),
      order: Number.isFinite(contribution.order) ? contribution.order : fallbackOrder,
    };
  }

  return {
    style: createBorderStyle(contribution),
    order: fallbackOrder,
  };
}

export function normalizeBorderEdge(
  edge: BorderEdge | BorderStyle | undefined,
): BorderEdge {
  if (!edge) return {};

  if (isLegacyBorderStyle(edge)) {
    const shared = {
      style: createBorderStyle(edge),
      order: 0,
    };
    return {
      start: { ...shared },
      end: { ...shared },
    };
  }

  return {
    start: normalizeBorderContribution(edge.start),
    end: normalizeBorderContribution(edge.end),
  };
}

export function getBorderEdgeOwnerForSide(side: BorderSide): BorderEdgeOwner {
  return side === "right" || side === "bottom" ? "start" : "end";
}

export function getBorderContributionForOwner(
  edge: BorderEdge | BorderStyle | undefined,
  owner: BorderEdgeOwner,
): BorderContribution | undefined {
  const normalized = normalizeBorderEdge(edge);
  return owner === "start" ? normalized.start : normalized.end;
}

export function getOwnerCellForBorderEdge(
  edge: BorderEdgeRef,
  owner: BorderEdgeOwner,
): CellCoord | null {
  if (edge.axis === "horizontal") {
    if (owner === "start") {
      return edge.line <= 0 ? null : { row: edge.line - 1, col: edge.offset };
    }
    return { row: edge.line, col: edge.offset };
  }

  if (owner === "start") {
    return edge.line <= 0 ? null : { row: edge.offset, col: edge.line - 1 };
  }
  return { row: edge.offset, col: edge.line };
}

export function withBorderEdgeContribution(
  edge: BorderEdge | BorderStyle | undefined,
  owner: BorderEdgeOwner,
  style: BorderStyle | null,
  order: number,
): BorderEdge | null {
  const next = cloneBorderEdge(edge);

  if (style) {
    next[owner] = {
      style: createBorderStyle(style),
      order,
    };
  } else {
    delete next[owner];
  }

  return next.start || next.end ? next : null;
}

export function getCellBorderEdgeRef(
  row: number,
  col: number,
  side: BorderSide,
): BorderEdgeRef {
  switch (side) {
    case "top":
      return { axis: "horizontal", line: row, offset: col };
    case "right":
      return { axis: "vertical", line: col + 1, offset: row };
    case "bottom":
      return { axis: "horizontal", line: row + 1, offset: col };
    case "left":
      return { axis: "vertical", line: col, offset: row };
  }
}

export function getCellBorderStyle(
  borderEdges: Record<string, BorderEdge | BorderStyle> | undefined,
  row: number,
  col: number,
  side: BorderSide,
): BorderStyle | undefined {
  const edge = getCellBorderEdgeRef(row, col, side);
  return getBorderContributionForOwner(
    borderEdges?.[createBorderEdgeKey(edge.axis, edge.line, edge.offset)],
    getBorderEdgeOwnerForSide(side),
  )?.style;
}

export function isBorderEdgeInsideMergedRegion(
  merges: Record<string, MergeRegion> | undefined,
  edge: BorderEdgeRef,
): boolean {
  for (const region of Object.values(merges ?? {})) {
    const bounds = normalizeBounds(region);

    if (edge.axis === "horizontal") {
      if (edge.line <= bounds.topLeft.row || edge.line > bounds.bottomRight.row) continue;
      if (edge.offset < bounds.topLeft.col || edge.offset > bounds.bottomRight.col) continue;
      return true;
    }

    if (edge.line <= bounds.topLeft.col || edge.line > bounds.bottomRight.col) continue;
    if (edge.offset < bounds.topLeft.row || edge.offset > bounds.bottomRight.row) continue;
    return true;
  }

  return false;
}

export function getBorderEdgeRefsForSide(
  side: BorderSide,
  bounds: RectBounds,
): BorderEdgeRef[] {
  const refs: BorderEdgeRef[] = [];
  switch (side) {
    case "top":
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col++) {
        refs.push({ axis: "horizontal", line: bounds.topLeft.row, offset: col });
      }
      break;
    case "right":
      for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row++) {
        refs.push({ axis: "vertical", line: bounds.bottomRight.col + 1, offset: row });
      }
      break;
    case "bottom":
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col++) {
        refs.push({ axis: "horizontal", line: bounds.bottomRight.row + 1, offset: col });
      }
      break;
    case "left":
      for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row++) {
        refs.push({ axis: "vertical", line: bounds.topLeft.col, offset: row });
      }
      break;
  }
  return refs;
}

export function translateBorderEdgeKey(
  key: string,
  rowOffset: number,
  colOffset: number,
): string | null {
  const edge = parseBorderEdgeKey(key);
  if (!edge) return null;

  return createBorderEdgeKey(
    edge.axis,
    edge.axis === "horizontal" ? edge.line + rowOffset : edge.line + colOffset,
    edge.axis === "horizontal" ? edge.offset + colOffset : edge.offset + rowOffset,
  );
}

export function isBorderEdgeInBounds(
  edge: BorderEdgeRef,
  bounds: RectBounds,
): boolean {
  if (edge.axis === "horizontal") {
    return (
      edge.line >= bounds.topLeft.row &&
      edge.line <= bounds.bottomRight.row + 1 &&
      edge.offset >= bounds.topLeft.col &&
      edge.offset <= bounds.bottomRight.col
    );
  }

  return (
    edge.line >= bounds.topLeft.col &&
    edge.line <= bounds.bottomRight.col + 1 &&
    edge.offset >= bounds.topLeft.row &&
    edge.offset <= bounds.bottomRight.row
  );
}

export function isBorderEdgeKeyInBounds(
  key: string,
  bounds: RectBounds,
): boolean {
  const edge = parseBorderEdgeKey(key);
  return edge ? isBorderEdgeInBounds(edge, bounds) : false;
}

export function hasBorderEdgesInBounds(
  borderEdges: Record<string, BorderEdge | BorderStyle> | undefined,
  bounds: RectBounds,
): boolean {
  return Object.entries(borderEdges ?? {}).some(([key, edge]) => {
    if (!isBorderEdgeKeyInBounds(key, bounds)) return false;
    const normalized = normalizeBorderEdge(edge);
    return !!(normalized.start || normalized.end);
  });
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
    case "horizontal":
      return [
        ...(bounds.topLeft.row > selectionBounds.topLeft.row ? ["top" as const] : []),
        ...(bounds.bottomRight.row < selectionBounds.bottomRight.row ? ["bottom" as const] : []),
      ];
    case "vertical":
      return [
        ...(bounds.bottomRight.col < selectionBounds.bottomRight.col ? ["right" as const] : []),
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
