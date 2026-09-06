import { doBoundsIntersect, isCoordInBounds, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import type { CellCoord, CellRange } from "@msheet/core/types";
import { createPivotGeneratedRegion, type PivotGeneratedRegion } from "@msheet/pivot";
import type { CommandRejection } from "../command-rejection";
import { storedCells, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell, AuthoredSheet, CalculatedCell } from "../model/workbook";

import type { CalculationBudget } from "../model/calculation-limits";

export interface PlacedRegion { readonly id: string; readonly sheetId: string; readonly range: Immutable<CellRange> }
export interface PivotPlacementFailure extends CommandRejection {
  readonly blocking?: {readonly kind: "source" | "merge" | "table" | "pivot" | "cell" | "spill"; readonly id?: string; readonly bounds: Immutable<RectBounds>};
}

/** Validate a proposed result against the candidate sheet and final sibling
 * regions. The caller must replace refreshed siblings' old regions with their
 * proposed regions before invoking this check; publication stays root-owned. */
export function preparePivotPlacement(input: {
  readonly budget?: CalculationBudget;
  readonly pivotId: string;
  readonly sheetId: string;
  readonly anchor: Immutable<CellCoord>;
  readonly layout: {readonly width: number; readonly height: number};
  readonly sheet: Immutable<Pick<AuthoredSheet, "gridRows" | "gridCols" | "cells" | "merges">> | undefined;
  readonly calculatedCells: CellStore<CalculatedCell>;
  readonly source: PlacedRegion | null;
  readonly tables: readonly PlacedRegion[];
  readonly pivots: readonly PlacedRegion[];
}): PivotPlacementFailure | {
  readonly status: "prepared";
  readonly region: Immutable<PivotGeneratedRegion> | null;
  readonly gridRows: number;
  readonly gridCols: number;
} {
  const reject = (code: string, message: string): PivotPlacementFailure => ({status: "rejected", code, message});
  const sheet = input.sheet;
  if (!sheet) return reject("missingDestinationSheet", "The PivotTable destination sheet does not exist.");
  const {row, col} = input.anchor, {width, height} = input.layout;
  if (![row, col, width, height].every(value => Number.isSafeInteger(value) && value >= 0)
    || !Number.isSafeInteger(row + height) || !Number.isSafeInteger(col + width)) {
    return reject("invalidDestination", "PivotTable placement requires safe integer coordinates and dimensions.");
  }
  if (row >= sheet.gridRows || col >= sheet.gridCols) return reject("destinationOutOfBounds", "The PivotTable anchor is outside the destination grid.");
  if (!width || !height) return ownData({status: "prepared", region: null, gridRows: sheet.gridRows, gridCols: sheet.gridCols});
  const region = createPivotGeneratedRegion(input.sheetId, input.anchor, input.layout);
  const bounds = normalizeBounds(region.range);
  const collision = (kind: NonNullable<PivotPlacementFailure["blocking"]>["kind"], other: RectBounds, id?: string): PivotPlacementFailure => ownData({
    status: "rejected", code: "pivotCollision", message: `The PivotTable result overlaps ${kind}.`, blocking: {kind, bounds: other, ...(id === undefined ? {} : {id})},
  });
  if (input.source && input.source.sheetId === input.sheetId && doBoundsIntersect(bounds, normalizeBounds(input.source.range))) return collision("source", normalizeBounds(input.source.range), input.source.id);
  for (const [id, merge] of Object.entries(sheet.merges)) {
    input.budget?.charge("maxCellReads", 1);
    const other = normalizeBounds(merge);
    if (doBoundsIntersect(bounds, other)) return collision("merge", other, id);
  }
  for (const table of input.tables) {
    input.budget?.charge("maxCellReads", 1);
    const other = normalizeBounds(table.range);
    if (table.sheetId === input.sheetId && doBoundsIntersect(bounds, other)) return collision("table", other, table.id);
  }
  for (const pivot of input.pivots) {
    input.budget?.charge("maxCellReads", 1);
    const other = normalizeBounds(pivot.range);
    if (pivot.id !== input.pivotId && pivot.sheetId === input.sheetId && doBoundsIntersect(bounds, other)) return collision("pivot", other, pivot.id);
  }
  // Sparse stores avoid iterating every empty coordinate in a large result.
  for (const [r, c, cell] of storedCells<CalculatedCell>(input.calculatedCells)) {
    input.budget?.charge("maxCellReads", 1);
    if (!cell.spill) continue;
    const spill = cell.spill;
    const other = spill.kind === "anchor"
      ? {topLeft: {row: r, col: c}, bottomRight: {row: r + spill.height - 1, col: c + spill.width - 1}}
      : {topLeft: {row: r, col: c}, bottomRight: {row: r, col: c}};
    if (doBoundsIntersect(bounds, other)) return collision("spill", other);
  }
  for (const [r, c, cell] of storedCells<AuthoredCell>(sheet.cells)) {
    input.budget?.charge("maxCellReads", 1);
    if (!isCoordInBounds(bounds, {row: r, col: c})) continue;
    const content = cell.content;
    if (content.kind === "formula" || content.value !== null || content.input.trim() !== "") {
      return collision("cell", {topLeft: {row: r, col: c}, bottomRight: {row: r, col: c}});
    }
  }
  return ownData({status: "prepared", region, gridRows: Math.max(sheet.gridRows, row + height), gridCols: Math.max(sheet.gridCols, col + width)});
}
