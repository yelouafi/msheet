import { normalizeBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type { SessionKernel } from "./session-kernel";

export interface SelectionSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface SelectionSessionStatePatch {
  editingCell?: CellCoord | null;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  selectedSheetObjectId?: string | null;
  selection?: SelectionState;
}

export interface SelectionSessionContext
  extends Pick<SessionKernel<SelectionSessionState, SelectionSessionStatePatch>,
    "engine" | "getState" | "setState"> {

}

export interface SpreadsheetSelectionSessionApi {
  addRange(anchor: CellCoord, extent?: CellCoord): void;
  setActiveCell(coord: CellCoord): void;
  setRange(anchor: CellCoord, extent: CellCoord): void;
}

/** @internal Cross-facet coordination surface used by SpreadsheetSession composition. */
export interface SelectionSessionInternalApi {
  buildState(anchor: CellCoord, extent: CellCoord, sheetId?: string): SelectionState;
  resolveCoord(coord: CellCoord, sheetId?: string): CellCoord;
}

export class SelectionSessionFacet implements SpreadsheetSelectionSessionApi {
  readonly internal: SelectionSessionInternalApi;

  constructor(private readonly context: SelectionSessionContext) {
    this.internal = {
      buildState: (anchor, extent, sheetId) => this.buildState(anchor, extent, sheetId),
      resolveCoord: (coord, sheetId) => this.resolveVisibleCoord(coord, sheetId),
    };
  }

  addRange(anchor: CellCoord, extent: CellCoord = anchor): void {
    const { activeCell, range } = this.buildRange(anchor, extent);
    const ranges = this.context.getState().selection.ranges;
    const nextRanges = ranges.some((existing) => rangesEqual(existing, range))
      ? ranges
      : [...ranges, range];

    this.context.setState({
      selectedSheetObjectId: null,
      selection: {
        activeCell,
        ranges: nextRanges,
      },
    });
  }

  private buildRange(
    anchor: CellCoord,
    extent: CellCoord,
    sheetId: string = this.context.getState().activeSheetId,
  ): {
    activeCell: CellCoord;
    range: SelectionRange;
  } {
    if (this.isWholeAxisSelection(anchor, extent)) {
      return {
        activeCell: this.resolveVisibleCoord(anchor, sheetId),
        range: {
          start: { ...anchor },
          end: { ...extent },
        },
      };
    }

    const resolvedAnchor = this.resolveVisibleCoord(anchor, sheetId);
    const resolvedExtent = this.resolveVisibleCoord(extent, sheetId);
    const expanded = this.context.engine.getExpandedBounds(
      sheetId,
      normalizeBounds({ start: resolvedAnchor, end: resolvedExtent }),
    );

    const end = {
      row:
        resolvedExtent.row >= resolvedAnchor.row
          ? expanded.bottomRight.row
          : expanded.topLeft.row,
      col:
        resolvedExtent.col >= resolvedAnchor.col
          ? expanded.bottomRight.col
          : expanded.topLeft.col,
    };

    return {
      activeCell: resolvedAnchor,
      range: { start: resolvedAnchor, end },
    };
  }

  private buildState(
    anchor: CellCoord,
    extent: CellCoord,
    sheetId: string = this.context.getState().activeSheetId,
  ): SelectionState {
    const { activeCell, range } = this.buildRange(anchor, extent, sheetId);
    return {
      activeCell,
      ranges: [range],
    };
  }

  setActiveCell(coord: CellCoord): void {
    const nextActiveCell = this.resolveVisibleCoord(coord);
    const selection = this.buildState(nextActiveCell, nextActiveCell);
    this.context.setState({
      selection,
      editingCell: null,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      selectedSheetObjectId: null,
    });
  }

  setRange(anchor: CellCoord, extent: CellCoord): void {
    const selection = this.buildState(anchor, extent);
    this.context.setState({
      selectedSheetObjectId: null,
      selection,
    });
  }

  private resolveCoord(
    coord: CellCoord,
    sheetId: string = this.context.getState().activeSheetId,
  ): CellCoord {
    return this.context.engine.getResolvedCoord(sheetId, coord);
  }

  private isWholeAxisSelection(
    anchor: CellCoord,
    extent: CellCoord,
  ): boolean {
    const requested = normalizeBounds({ start: anchor, end: extent });
    const { rows, cols } = this.context.engine.getState().config;
    const spansAllRows =
      requested.topLeft.row === 0 && requested.bottomRight.row === rows - 1;
    const spansAllCols =
      requested.topLeft.col === 0 && requested.bottomRight.col === cols - 1;
    return spansAllRows || spansAllCols;
  }

  private findNearestVisibleAxisIndex(
    axis: "row" | "column",
    index: number,
    sheetId: string = this.context.getState().activeSheetId,
  ): number {
    const { rows, cols } = this.context.engine.getState().config;
    const limit = axis === "row" ? rows : cols;
    const hiddenMap = axis === "row"
      ? this.context.engine.getEffectiveHiddenRows(sheetId)
      : this.context.engine.getEffectiveHiddenColumns(sheetId);
    const clamped = Math.max(0, Math.min(index, limit - 1));

    if (!hiddenMap[clamped]) {
      return clamped;
    }

    for (let forward = clamped + 1; forward < limit; forward += 1) {
      if (!hiddenMap[forward]) {
        return forward;
      }
    }

    for (let backward = clamped - 1; backward >= 0; backward -= 1) {
      if (!hiddenMap[backward]) {
        return backward;
      }
    }

    return clamped;
  }

  private resolveVisibleCoord(
    coord: CellCoord,
    sheetId: string = this.context.getState().activeSheetId,
  ): CellCoord {
    const resolved = this.resolveCoord(coord, sheetId);
    return this.resolveCoord({
      row: this.findNearestVisibleAxisIndex("row", resolved.row, sheetId),
      col: this.findNearestVisibleAxisIndex("column", resolved.col, sheetId),
    }, sheetId);
  }
}

function rangesEqual(a: SelectionRange, b: SelectionRange): boolean {
  return (
    a.start.row === b.start.row &&
    a.start.col === b.start.col &&
    a.end.row === b.end.row &&
    a.end.col === b.end.col
  );
}
