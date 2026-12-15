import {isCellCoordinate} from "@msheet/core/cell-address";
import { CellStoreBuilder } from "../internal/cell-store-builder";
import { readStoredCell, storedCells, type CellEditor, type CellStore } from "../internal/cell-store";
import type { CalculationBudget } from "../model/calculation-limits";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";

import type {Location, LocationKey, LocationCodec} from "../internal/location-codec";
export type {Location} from "../internal/location-codec";

/** A spill rectangle: its upper-left anchor and extent. */
export interface SpillRect { readonly row: number; readonly col: number; readonly height: number; readonly width: number }

/** The array limit for a spill of this extent (a quotient, so a huge extent never overflows). */
export const spillWithinArrayLimit = (height: number, width: number, maxArrayCells: number): boolean => height <= maxArrayCells / width;

/** Authored occupancy blocks a spill regardless of whether its reads are circular. */
export function spillHasAuthoredObstruction(anchor: Location, height: number, width: number,
  cells: CellStore<AuthoredCell>, chargeRead: () => void): boolean {
  for (let row = 0; row < height; row++) for (let col = 0; col < width; col++) {
    if (!row && !col) continue;
    chargeRead();
    const authored = readStoredCell(cells, anchor.row + row, anchor.col + col);
    if (authored.present && (authored.value.content.kind === "formula"
      || authored.value.content.input.trim() !== "" || authored.value.content.value !== null)) return true;
  }
  return false;
}

/** A saved claim must also fit the worksheet grid from its anchor. */
export const spillFitsGrid = (rect: SpillRect, gridRows: number, gridCols: number): boolean =>
  rect.height <= gridRows - rect.row && rect.width <= gridCols - rect.col;

/** The single definition of a valid claim shape, used on load (planSavedSpillClaims) and by the placement
 * limit: it fits the grid and the array limit. Overlap between claims is decided over the whole set
 * with `spillRectsOverlap`. */
export const isValidSpillClaim = (rect: SpillRect, gridRows: number, gridCols: number, maxArrayCells: number): boolean =>
  spillFitsGrid(rect, gridRows, gridCols) && spillWithinArrayLimit(rect.height, rect.width, maxArrayCells);

/** Do two rectangles of one worksheet share a cell? Decided between rectangles, never by walking their cells. */
export const spillRectsOverlap = (a: SpillRect, b: SpillRect): boolean =>
  a.row < b.row + b.height && b.row < a.row + a.height && a.col < b.col + b.width && b.col < a.col + a.width;

/** Maps every non-anchor cell of the given spills to its anchor. */
export function spillCells(locations: LocationCodec, anchors: Readonly<Record<string, CellStore<{ readonly height: number; readonly width: number }>>>): Map<LocationKey, Location> {
  const owners = new Map<LocationKey, Location>();
  for (const [sheetId, store] of Object.entries(anchors)) for (const [row, col, spill] of storedCells(store)) {
    let anchor: Location | undefined;
    for (let r = 0; r < spill.height; r++) for (let c = 0; c < spill.width; c++) {
      if ((r || c) && isCellCoordinate(row + r, col + c)) {
        anchor ??= locations.location(locations.key({sheetId, row, col}));
        owners.set(locations.key({ sheetId, row: row + r, col: col + c }), anchor);
      }
    }
  }
  return owners;
}

/** Who holds a cell when two spills want it (owner decision Q1; Excel 16.113.3, probed 2026-10-10).
 * `heldAliases` maps the cells shown by the version being replaced to their anchors (read on each call, as
 * the caller replaces it when a restart adopts the placed spills); `releasedClaims` holds the anchors a
 * placement rewrote with a different formula, which hold nothing. */
export function createSpillClaims(locations: LocationCodec, heldAliases: () => ReadonlyMap<LocationKey, Location>, releasedClaims: ReadonlySet<LocationKey>) {
  const claimHolder = (cell: LocationKey): LocationKey | undefined => {
    const anchor = heldAliases().get(cell);
    if (!anchor) return undefined;
    const key = locations.key(anchor);
    return releasedClaims.has(key) ? undefined : key;
  };
  /** The spill that keeps the cells `overlap` of two rival spills: the one that held any of them
   * (when both did, or neither, the upper-left anchor, a documented divergence from Excel's unsaved order). */
  function claimWinner(a: LocationKey, b: LocationKey, overlap: readonly LocationKey[]): LocationKey {
    const aHeld = overlap.some(cell => claimHolder(cell) === a), bHeld = overlap.some(cell => claimHolder(cell) === b);
    if (aHeld !== bHeld) return aHeld ? a : b;
    const first = locations.location(a), second = locations.location(b);
    return first.row < second.row || first.row === second.row && first.col < second.col ? a : b;
  }
  return { claimHolder, claimWinner };
}

/** The other spills on the cells of the spill `height` x `width` at `anchor` (its own anchor excluded): the
 * ones already placed in this pass, and (a hint, verified at the end of the pass) the ones the previous pass
 * placed that this pass has not reached yet. Each maps a rival anchor to the cells contested with it;
 * `contested` lists the keys (self and rivals) that took part in a collision. */
export function scanSpillRivals(locations: LocationCodec, anchor: Location, height: number, width: number, placedAliases: ReadonlyMap<LocationKey, Location>,
  hintAliases: ReadonlyMap<LocationKey, Location>): { placedRivals: Map<LocationKey, LocationKey[]>; hintedRivals: Map<LocationKey, LocationKey[]>; contested: LocationKey[] } {
  const placedRivals = new Map<LocationKey, LocationKey[]>(), hintedRivals = new Map<LocationKey, LocationKey[]>(), contested: LocationKey[] = [];
  const self = locations.key(anchor);
  for (let row = 0; row < height; row++) for (let col = 0; col < width; col++) {
    if (!row && !col) continue;
    const cell = locations.key({ ...anchor, row: anchor.row + row, col: anchor.col + col });
    const placed = placedAliases.get(cell);
    const rival = placed ?? hintAliases.get(cell);
    if (!rival) continue;
    const rivalKey = locations.key(rival);
    if (rivalKey === self) continue;
    const rivals = placed ? placedRivals : hintedRivals;
    const cells = rivals.get(rivalKey);
    if (cells) cells.push(cell); else rivals.set(rivalKey, [cell]);
    contested.push(self, rivalKey);
  }
  return { placedRivals, hintedRivals, contested };
}

/** Collapses the spill anchored at `at`: deletes its member cells and their aliases and returns its extent,
 * leaving the anchor for the caller to rewrite. Returns undefined when `at` holds no spill anchor. It is
 * the one entry point both for a placed spill that is evicted and for one that collapses to a resource error. */
export function collapseSpillMembers(locations: LocationCodec, editor: Pick<CellEditor<CalculatedCell>, "read" | "delete">, projectedAliases: Map<LocationKey, Location>, at: Location):
  { height: number; width: number } | undefined {
  const cell = editor.read(at.row, at.col);
  if (!cell.present || cell.value.spill?.kind !== "anchor") return undefined;
  const { height, width } = cell.value.spill;
  for (let row = 0; row < height; row++) for (let col = 0; col < width; col++) {
    if (!row && !col) continue;
    editor.delete(at.row + row, at.col + col);
    const key = locations.key({ ...at, row: at.row + row, col: at.col + col });
    projectedAliases.delete(key);
  }
  return { height, width };
}

type SpillExtent = { readonly height: number; readonly width: number };

/** The spills a version holds, with one worksheet's anchors moved by a structural edit. A held
 * rectangle follows its anchor and keeps its size (the formula is evaluated again afterwards); an
 * anchor that has no destination holds nothing. Other worksheets keep theirs. */
export function* planMovedSpillClaims(anchors: Readonly<Record<string, CellStore<SpillExtent>>>, sheetId: string,
  map: (cell: { readonly row: number; readonly col: number }) => { readonly row: number; readonly col: number } | null,
  budget: CalculationBudget): Generator<void, Record<string, CellStore<SpillExtent>>, unknown> {
  const moved = new CellStoreBuilder<SpillExtent>();
  let work = 0;
  for (const [row, col, extent] of storedCells(anchors[sheetId] ?? null)) {
    budget.charge("maxCellReads", 1);
    if (++work % 128 === 0) yield;
    const destination = map({ row, col });
    if (destination) moved.add(destination.row, destination.col, extent);
  }
  return { ...anchors, [sheetId]: yield* moved.planFinish() };
}
