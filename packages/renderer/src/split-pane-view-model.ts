import type { LayoutRect } from "@msheet/grid-layout";

export type GridSplitPaneAxis = "horizontal" | "vertical";

export type GridSplitPaneId =
  | "single"
  | "top"
  | "bottom"
  | "left"
  | "right"
  | "top-left"
  | "top-right"
  | "bottom-left"
  | "bottom-right";

export interface GridSplitPanePreference {
  horizontalRatio: number | null;
  verticalRatio: number | null;
}

export interface GridSplitPaneScrollPosition {
  scrollLeft: number;
  scrollTop: number;
}

export type GridSplitPaneScrollPositions = Partial<
  Record<GridSplitPaneId, GridSplitPaneScrollPosition>
>;

export interface GridSplitPaneBarViewModel {
  axis: GridSplitPaneAxis;
  cursor: "col-resize" | "row-resize";
  rect: LayoutRect;
  testId: "grid-horizontal-split-bar" | "grid-vertical-split-bar";
}

export interface GridSplitPaneViewportViewModel {
  id: GridSplitPaneId;
  rect: LayoutRect;
  scroll: GridSplitPaneScrollPosition;
}

export interface GridSplitPaneViewModel {
  activePaneId: GridSplitPaneId;
  bars: readonly GridSplitPaneBarViewModel[];
  dragBounds: LayoutRect;
  enabled: boolean;
  horizontalRatio: number | null;
  panes: readonly GridSplitPaneViewportViewModel[];
  verticalRatio: number | null;
}

export interface CreateGridSplitPaneViewModelInput {
  activePaneId?: GridSplitPaneId | null;
  barSize?: number;
  minPaneSize?: number;
  preference?: Partial<GridSplitPanePreference> | null;
  scrolls?: GridSplitPaneScrollPositions;
  sheetSurfaceRect: LayoutRect;
}

export interface ResolveGridSplitPaneDragRatioInput {
  axis: GridSplitPaneAxis;
  barSize?: number;
  minPaneSize?: number;
  point: { x: number; y: number };
  surfaceRect: LayoutRect;
}

export const DEFAULT_GRID_SPLIT_BAR_SIZE = 6;
export const DEFAULT_GRID_SPLIT_MIN_PANE_SIZE = 72;

const ZERO_SCROLL: GridSplitPaneScrollPosition = {
  scrollLeft: 0,
  scrollTop: 0,
};

export const NO_GRID_SPLIT_PANE_PREFERENCE: GridSplitPanePreference = {
  horizontalRatio: null,
  verticalRatio: null,
};

export function createGridSplitPaneViewModel({
  activePaneId,
  barSize = DEFAULT_GRID_SPLIT_BAR_SIZE,
  minPaneSize = DEFAULT_GRID_SPLIT_MIN_PANE_SIZE,
  preference,
  scrolls = {},
  sheetSurfaceRect,
}: CreateGridSplitPaneViewModelInput): GridSplitPaneViewModel {
  const horizontalRatio = resolveEnabledSplitRatio(
    preference?.horizontalRatio,
    sheetSurfaceRect.height,
    barSize,
    minPaneSize,
  );
  const verticalRatio = resolveEnabledSplitRatio(
    preference?.verticalRatio,
    sheetSurfaceRect.width,
    barSize,
    minPaneSize,
  );
  const bars: GridSplitPaneBarViewModel[] = [];

  const verticalBar = verticalRatio === null
    ? null
    : createSplitBarRect(
        "vertical",
        verticalRatio,
        sheetSurfaceRect,
        barSize,
      );
  const horizontalBar = horizontalRatio === null
    ? null
    : createSplitBarRect(
        "horizontal",
        horizontalRatio,
        sheetSurfaceRect,
        barSize,
      );

  if (verticalBar) {
    bars.push({
      axis: "vertical",
      cursor: "col-resize",
      rect: verticalBar,
      testId: "grid-vertical-split-bar",
    });
  }
  if (horizontalBar) {
    bars.push({
      axis: "horizontal",
      cursor: "row-resize",
      rect: horizontalBar,
      testId: "grid-horizontal-split-bar",
    });
  }

  const panes = createSplitPaneViewports({
    horizontalBar,
    scrolls,
    sheetSurfaceRect,
    verticalBar,
  });
  const resolvedActivePaneId = panes.some((pane) => pane.id === activePaneId)
    ? activePaneId!
    : panes[0]?.id ?? "single";

  return {
    activePaneId: resolvedActivePaneId,
    bars,
    dragBounds: { ...sheetSurfaceRect },
    enabled: bars.length > 0,
    horizontalRatio,
    panes,
    verticalRatio,
  };
}

export function getGridSplitPaneAtPoint(
  model: Pick<GridSplitPaneViewModel, "panes">,
  point: { x: number; y: number },
): GridSplitPaneViewportViewModel | null {
  return model.panes.find((pane) => isPointInsideRect(point, pane.rect)) ?? null;
}

export function hitTestGridSplitPaneBar(
  model: Pick<GridSplitPaneViewModel, "bars">,
  point: { x: number; y: number },
): GridSplitPaneBarViewModel | null {
  return model.bars.find((bar) => isPointInsideRect(point, bar.rect)) ?? null;
}

export function resolveGridSplitPaneDragRatio({
  axis,
  barSize = DEFAULT_GRID_SPLIT_BAR_SIZE,
  minPaneSize = DEFAULT_GRID_SPLIT_MIN_PANE_SIZE,
  point,
  surfaceRect,
}: ResolveGridSplitPaneDragRatioInput): number | null {
  const surfaceStart = axis === "vertical"
    ? surfaceRect.left
    : surfaceRect.top;
  const surfaceSize = axis === "vertical"
    ? surfaceRect.width
    : surfaceRect.height;
  const coordinate = axis === "vertical" ? point.x : point.y;

  if (surfaceSize < minPaneSize * 2 + barSize) return null;
  const local = coordinate - surfaceStart;
  if (local <= minPaneSize / 2 || local >= surfaceSize - minPaneSize / 2) {
    return null;
  }

  return clamp(
    local / surfaceSize,
    (minPaneSize + barSize / 2) / surfaceSize,
    1 - ((minPaneSize + barSize / 2) / surfaceSize),
  );
}

export function getGridSplitPaneAxisPeers(
  panes: readonly GridSplitPaneViewportViewModel[],
  activePaneId: GridSplitPaneId,
): {
  horizontal: readonly GridSplitPaneId[];
  vertical: readonly GridSplitPaneId[];
} {
  const active = panes.find((pane) => pane.id === activePaneId);
  if (!active) return { horizontal: [], vertical: [] };

  return {
    horizontal: panes
      .filter((pane) => pane.rect.left === active.rect.left)
      .map((pane) => pane.id),
    vertical: panes
      .filter((pane) => pane.rect.top === active.rect.top)
      .map((pane) => pane.id),
  };
}

function createSplitPaneViewports({
  horizontalBar,
  scrolls,
  sheetSurfaceRect,
  verticalBar,
}: {
  horizontalBar: LayoutRect | null;
  scrolls: GridSplitPaneScrollPositions;
  sheetSurfaceRect: LayoutRect;
  verticalBar: LayoutRect | null;
}): GridSplitPaneViewportViewModel[] {
  const columns = verticalBar
    ? [
        {
          key: "left" as const,
          left: sheetSurfaceRect.left,
          width: verticalBar.left - sheetSurfaceRect.left,
        },
        {
          key: "right" as const,
          left: verticalBar.left + verticalBar.width,
          width: sheetSurfaceRect.left + sheetSurfaceRect.width
            - verticalBar.left - verticalBar.width,
        },
      ]
    : [{
        key: null,
        left: sheetSurfaceRect.left,
        width: sheetSurfaceRect.width,
      }];
  const rows = horizontalBar
    ? [
        {
          key: "top" as const,
          top: sheetSurfaceRect.top,
          height: horizontalBar.top - sheetSurfaceRect.top,
        },
        {
          key: "bottom" as const,
          top: horizontalBar.top + horizontalBar.height,
          height: sheetSurfaceRect.top + sheetSurfaceRect.height
            - horizontalBar.top - horizontalBar.height,
        },
      ]
    : [{
        key: null,
        top: sheetSurfaceRect.top,
        height: sheetSurfaceRect.height,
      }];

  return rows.flatMap((row) => columns.map((column) => {
    const id = getSplitPaneId(row.key, column.key);
    return {
      id,
      rect: {
        height: row.height,
        left: column.left,
        top: row.top,
        width: column.width,
      },
      scroll: normalizeScroll(scrolls[id]),
    };
  }));
}

function getSplitPaneId(
  row: "top" | "bottom" | null,
  column: "left" | "right" | null,
): GridSplitPaneId {
  if (row && column) return `${row}-${column}`;
  return row ?? column ?? "single";
}

function createSplitBarRect(
  axis: GridSplitPaneAxis,
  ratio: number,
  surface: LayoutRect,
  barSize: number,
): LayoutRect {
  if (axis === "vertical") {
    return {
      height: surface.top + surface.height,
      left: surface.left + surface.width * ratio - barSize / 2,
      top: 0,
      width: barSize,
    };
  }

  return {
    height: barSize,
    left: 0,
    top: surface.top + surface.height * ratio - barSize / 2,
    width: surface.left + surface.width,
  };
}

function resolveEnabledSplitRatio(
  value: number | null | undefined,
  surfaceSize: number,
  barSize: number,
  minPaneSize: number,
): number | null {
  if (value === null || value === undefined || !Number.isFinite(value)) return null;
  if (surfaceSize < minPaneSize * 2 + barSize) return null;
  return clamp(
    value,
    (minPaneSize + barSize / 2) / surfaceSize,
    1 - ((minPaneSize + barSize / 2) / surfaceSize),
  );
}

function normalizeScroll(
  scroll: GridSplitPaneScrollPosition | undefined,
): GridSplitPaneScrollPosition {
  return scroll
    ? {
        scrollLeft: Math.max(0, Number.isFinite(scroll.scrollLeft) ? scroll.scrollLeft : 0),
        scrollTop: Math.max(0, Number.isFinite(scroll.scrollTop) ? scroll.scrollTop : 0),
      }
    : { ...ZERO_SCROLL };
}

function isPointInsideRect(
  point: { x: number; y: number },
  rect: LayoutRect,
): boolean {
  return point.x >= rect.left
    && point.x < rect.left + rect.width
    && point.y >= rect.top
    && point.y < rect.top + rect.height;
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(value, max));
}
