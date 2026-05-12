import { MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";

export type GridResizeAxis = "column" | "row";

export interface GridResizePreview {
  axis: GridResizeAxis;
  currentClientPos: number;
  size: number;
}

export const MIN_COL_WIDTH = 30;

export interface GridResizeSession {
  axis: GridResizeAxis;
  index: number;
  targetIndexes: number[];
  startClientPos: number;
  startSize: number;
  currentSize: number;
}

export function createAutoExpandedRowKey(sheetId: string, row: number): string {
  return `${sheetId}:${row}`;
}

function getGridResizeMinSize(axis: GridResizeAxis): number {
  return axis === "column" ? MIN_COL_WIDTH : MIN_ROW_HEIGHT;
}

export function clampGridResizeSize(axis: GridResizeAxis, size: number): number {
  return Math.max(getGridResizeMinSize(axis), Math.round(size));
}

export function createGridResizeSession(
  axis: GridResizeAxis,
  index: number,
  targetIndexes: number[],
  startClientPos: number,
  startSize: number,
): GridResizeSession {
  const initialSize = clampGridResizeSize(axis, startSize);
  return {
    axis,
    index,
    targetIndexes,
    startClientPos,
    startSize: initialSize,
    currentSize: initialSize,
  };
}

function getGridResizePreview(session: GridResizeSession): GridResizePreview {
  return {
    axis: session.axis,
    size: session.currentSize,
    currentClientPos: session.startClientPos + (session.currentSize - session.startSize),
  };
}

export function updateGridResizeSession(
  session: GridResizeSession,
  clientPos: number,
): GridResizePreview {
  session.currentSize = clampGridResizeSize(
    session.axis,
    session.startSize + (clientPos - session.startClientPos),
  );
  return getGridResizePreview(session);
}

export function getGridResizeClientPos(
  axis: GridResizeAxis,
  event: Pick<GridResizePointerPosition, "clientX" | "clientY">,
): number {
  return axis === "column" ? event.clientX : event.clientY;
}

export function getGridResizeCursor(axis: GridResizeAxis): "col-resize" | "row-resize" {
  return axis === "column" ? "col-resize" : "row-resize";
}

interface GridResizePointerPosition {
  clientX: number;
  clientY: number;
}
