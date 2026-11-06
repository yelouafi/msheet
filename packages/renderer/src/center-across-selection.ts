import {SHEET_TEXT_COLUMN_CAP as CENTER_ACROSS_SELECTION_COLUMN_CAP} from "@msheet/core/spreadsheet-defaults";

/** Clip and visual controls keep centre-across owners cell-local in every projection. */
export function plainCenter(format: {wrapStyle?: string; dataBar?: unknown; iconSet?: unknown} | undefined): boolean {
  return format?.wrapStyle === "clip" || Boolean(format?.dataBar || format?.iconSet);
}

/** Sheet-space input shared by canvas and print projection. Alignment is
 * the session's effective (post-conditional-formatting) fact, never authored format. */
export interface CenterAcrossSelectionCell {
  centerAcrossSelection: boolean;
  hasContent: boolean;
  isMerged: boolean;
  plainCenter?: boolean;
}
export interface CenterAcrossSelectionRun {
  row: number;
  ownerCol: number;
  endCol: number;
  left: number;
  width: number;
}
export {CENTER_ACROSS_SELECTION_COLUMN_CAP};

/** One resolver per sheet/frame, shared by panes. Each candidate is inspected
 * once; a run is bounded from its owner, independently of the requested window.
 * Zero-width columns consume the physical-column cap but otherwise are skipped. */
export function createCenterAcrossSelectionRunResolver(input: {
  columnBoundaries: readonly number[];
  readCell: (row: number, col: number) => CenterAcrossSelectionCell;
}) {
  const {columnBoundaries: xs, readCell} = input;
  const rows = new Map<number, {ranges: [number, number][]; inspected: Set<number>; owners: Map<number, CenterAcrossSelectionRun>; followers: Set<number>}>();
  function rowState(row: number) {
    let state = rows.get(row);
    if (!state) {state = {ranges: [], inspected: new Set(), owners: new Map(), followers: new Set()}; rows.set(row, state);}
    return state;
  }
  function ensureRow(row: number, start: number, end: number) {
    const state = rowState(row);
    if (state.ranges.some(([left, right]) => left <= start && right >= end)) return;
    const scanLeft = (startCol: number) => {
      let first = Math.max(0, startCol);
      const limit = Math.max(0, first - CENTER_ACROSS_SELECTION_COLUMN_CAP);
      for (let col = first - 1; col >= limit; col--) {
        first = col;
        if (xs[col] === xs[col + 1]) continue;
        const cell = readCell(row, col);
        if (!cell.centerAcrossSelection || cell.hasContent || cell.isMerged) break;
      }
      return first;
    };
    let first = scanLeft(start);
    if (xs[first] !== xs[first + 1]) {
      const cell = readCell(row, first);
      // The nearest owner also needs its left neighbour's ownership for
      // overflow blocking. Resolve that preceding run before projecting.
      if (cell.centerAcrossSelection && cell.hasContent && !cell.isMerged) first = scanLeft(first);
    }
    const last = Math.min(xs.length - 2, end);
    for (let col = first; col <= last; col++) {
      if (state.inspected.has(col)) continue;
      state.inspected.add(col);
      if (xs[col] === xs[col + 1]) continue;
      const cell = readCell(row, col);
      if (!cell.centerAcrossSelection || !cell.hasContent || cell.isMerged || cell.plainCenter) continue;
      let endCol = col;
      const cap = Math.min(xs.length - 2, col + CENTER_ACROSS_SELECTION_COLUMN_CAP - 1);
      for (let next = col + 1; next <= cap; next++) {
        if (xs[next] !== xs[next + 1]) {
          const follower = readCell(row, next);
          if (!follower.centerAcrossSelection || follower.hasContent || follower.isMerged) break;
          state.followers.add(next);
        }
        endCol = next;
      }
      state.owners.set(col, {row, ownerCol: col, endCol, left: xs[col]!, width: xs[endCol + 1]! - xs[col]!});
    }
    state.ranges.push([start, end]);
  }
  return {
    ensureRow,
    resolveRow(row: number, start: number, end: number) {
      ensureRow(row, start, end);
      return [...rowState(row).owners.values()].filter(run => run.ownerCol <= end && run.endCol >= start);
    },
    ownerRun(row: number, col: number) {return rowState(row).owners.get(col);},
    isFollower(row: number, col: number) {return rowState(row).followers.has(col);},
  };
}
