import type {
  CellCoord,
  SheetObject,
  SheetObjectAnchor,
} from "./types";
import { cloneChartSpec } from "./charts";

export const DEFAULT_SHEET_OBJECT_WIDTH = 360;
export const DEFAULT_SHEET_OBJECT_HEIGHT = 240;

export interface SheetObjectAnchorInput {
  cell: CellCoord;
  offsetX?: number;
  offsetY?: number;
  width?: number;
  height?: number;
}

function normalizeInteger(value: number | undefined, fallback: number, min: number): number {
  if (typeof value !== "number" || !Number.isFinite(value)) return fallback;
  return Math.max(min, Math.floor(value));
}

function normalizeOffset(value: number | undefined): number {
  if (typeof value !== "number" || !Number.isFinite(value)) return 0;
  return Math.floor(value);
}

function normalizeCoord(coord: CellCoord | undefined): CellCoord | null {
  if (!coord) return null;
  const row = normalizeInteger(coord.row, -1, -1);
  const col = normalizeInteger(coord.col, -1, -1);
  if (row < 0 || col < 0) return null;
  return { row, col };
}

export function normalizeSheetObjectAnchor(
  input: SheetObjectAnchorInput | SheetObjectAnchor,
): SheetObjectAnchor | null {
  const cell = normalizeCoord(input.cell);
  if (!cell) return null;

  return {
    cell,
    offsetX: normalizeOffset(input.offsetX),
    offsetY: normalizeOffset(input.offsetY),
    width: normalizeInteger(input.width, DEFAULT_SHEET_OBJECT_WIDTH, 24),
    height: normalizeInteger(input.height, DEFAULT_SHEET_OBJECT_HEIGHT, 24),
  };
}

export function cloneSheetObjectAnchor(anchor: SheetObjectAnchor): SheetObjectAnchor {
  return {
    cell: { ...anchor.cell },
    offsetX: anchor.offsetX,
    offsetY: anchor.offsetY,
    width: anchor.width,
    height: anchor.height,
  };
}

export function cloneSheetObject(object: SheetObject): SheetObject {
  switch (object.kind) {
    case "chart":
      return {
        ...object,
        anchor: cloneSheetObjectAnchor(object.anchor),
        ...(object.chart ? { chart: cloneChartSpec(object.chart) } : {}),
      };
    case "slicer":
      return {
        ...object,
        anchor: cloneSheetObjectAnchor(object.anchor),
        slicer: {
          ...object.slicer,
          pivotTableIds: [...object.slicer.pivotTableIds],
          ...(object.slicer.selectedMemberKeys
            ? { selectedMemberKeys: [...object.slicer.selectedMemberKeys] }
          : {}),
        },
      };
    case "image":
      return {
        ...object,
        anchor: cloneSheetObjectAnchor(object.anchor),
        image: { ...object.image },
      };
  }
}

export function cloneSheetObjects(
  objects: Record<string, SheetObject> | undefined,
): Record<string, SheetObject> {
  const result: Record<string, SheetObject> = {};
  for (const [key, object] of Object.entries(objects ?? {})) {
    result[key] = cloneSheetObject(object);
  }
  return result;
}
