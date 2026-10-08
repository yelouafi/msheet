import {
  areBoundsEqual,
  cellBounds,
  doBoundsIntersect,
  isBoundsContained,
  isCoordInBounds,
  isSingleCellBounds,
  normalizeBounds,
  unionBounds,
  type RectBounds,
} from "./bounds";
import { cellKey } from "./cell-address";
import type { CellCoord, MergeRegion, Worksheet } from "./types";
import type { DeepReadonly } from "./readonly";

type WorksheetReadInput = DeepReadonly<Pick<Worksheet, "merges">>;

export interface MergeInfo {
  anchor: CellCoord;
  region: MergeRegion;
  isAnchor: boolean;
}

export type MergeSelectionMode = "all" | "horizontal" | "vertical";

export interface MergeCommandResult {
  ok: boolean;
  reason?: "single-cell" | "overlap" | "missing-sheet" | "out-of-grid" | "protected-region";
  changed?: boolean;
}

export function ensureSheetMerges(sheet: Worksheet): Record<string, MergeRegion> {
  sheet.merges ??= {};
  return sheet.merges;
}

export function getMergeTargets(
  bounds: RectBounds,
  mode: MergeSelectionMode = "all",
): RectBounds[] {
  const normalized = normalizeBounds(bounds);

  if (mode === "all") {
    return isSingleCellBounds(normalized) ? [] : [normalized];
  }

  if (mode === "horizontal") {
    if (normalized.topLeft.col === normalized.bottomRight.col) return [];

    const result: RectBounds[] = [];
    for (let row = normalized.topLeft.row; row <= normalized.bottomRight.row; row++) {
      result.push({
        topLeft: { row, col: normalized.topLeft.col },
        bottomRight: { row, col: normalized.bottomRight.col },
      });
    }
    return result;
  }

  if (normalized.topLeft.row === normalized.bottomRight.row) return [];

  const result: RectBounds[] = [];
  for (let col = normalized.topLeft.col; col <= normalized.bottomRight.col; col++) {
    result.push({
      topLeft: { row: normalized.topLeft.row, col },
      bottomRight: { row: normalized.bottomRight.row, col },
    });
  }
  return result;
}

export function canMergeBounds(
  sheet: WorksheetReadInput | undefined,
  bounds: RectBounds,
  mode: MergeSelectionMode = "all",
): MergeCommandResult {
  if (!sheet) return { ok: false, reason: "missing-sheet" };

  const targets = getMergeTargets(bounds, mode);
  if (targets.length === 0) {
    return { ok: false, reason: "single-cell" };
  }

  let changed = false;
  for (const target of targets) {
    const overlaps = findIntersectingMerges(sheet, target);
    if (overlaps.length === 0) {
      changed = true;
      continue;
    }

    if (
      overlaps.length === 1 &&
      overlaps[0].key === cellKey(target.topLeft.row, target.topLeft.col) &&
      areBoundsEqual(normalizeBounds(overlaps[0].region), target)
    ) {
      continue;
    }

    return { ok: false, reason: "overlap" };
  }

  return { ok: true, changed };
}

export function getMergeInfo(sheet: WorksheetReadInput | undefined, coord: CellCoord): MergeInfo | null {
  if (!sheet) return null;

  const merges = sheet.merges ?? {};
  const anchorKey = cellKey(coord.row, coord.col);
  const directRegion = merges[anchorKey];
  if (directRegion) {
    return {
      anchor: { ...directRegion.start },
      region: { start: { ...directRegion.start }, end: { ...directRegion.end } },
      isAnchor: true,
    };
  }

  for (const region of Object.values(merges)) {
    const bounds = normalizeBounds(region);
    if (!isCoordInBounds(bounds, coord)) continue;
    return {
      anchor: { ...region.start },
      region: { start: { ...region.start }, end: { ...region.end } },
      isAnchor: false,
    };
  }

  return null;
}

export function getMergeBounds(sheet: WorksheetReadInput | undefined, coord: CellCoord): RectBounds {
  const info = getMergeInfo(sheet, coord);
  return info ? normalizeBounds(info.region) : cellBounds(coord);
}

export function resolveMergeAnchor(sheet: WorksheetReadInput | undefined, coord: CellCoord): CellCoord {
  const info = getMergeInfo(sheet, coord);
  return info ? { ...info.anchor } : { ...coord };
}

export function findIntersectingMerges(
  sheet: WorksheetReadInput | undefined,
  bounds: RectBounds,
): Array<{ key: string; region: MergeRegion }> {
  if (!sheet) return [];
  const result: Array<{ key: string; region: MergeRegion }> = [];
  for (const [key, region] of Object.entries(sheet.merges ?? {})) {
    if (doBoundsIntersect(bounds, normalizeBounds(region))) {
      result.push({ key, region });
    }
  }
  return result;
}

export function expandBoundsToMergedRegions(
  sheet: WorksheetReadInput | undefined,
  initialBounds: RectBounds,
): RectBounds {
  if (!sheet) return initialBounds;

  let expanded = normalizeBounds(initialBounds);
  let changed = true;

  while (changed) {
    changed = false;
    for (const region of Object.values(sheet.merges ?? {})) {
      const mergeBounds = normalizeBounds(region);
      if (!doBoundsIntersect(expanded, mergeBounds)) continue;
      if (isBoundsContained(expanded, mergeBounds)) continue;
      expanded = unionBounds(expanded, mergeBounds);
      changed = true;
    }
  }

  return expanded;
}
