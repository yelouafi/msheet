import type {
  WorksheetOutlineAxis,
  WorksheetOutlineGroup,
} from "@msheet/core/types";
import { getWorksheetOutlineGroupLevel } from "@msheet/core/worksheet-outline";
import type { GridLayoutMetrics, LayoutRect } from "@msheet/grid-layout";
import type { GridOverlayViewModelBase } from "./grid-overlay-view-model";
import type {
  AxisHeaderRenderPane,
  GridRenderTransaction,
} from "./transaction";

const OUTLINE_CONTROL_SIZE = 14;
const OUTLINE_CONTROL_GAP = 2;

export interface GridOutlineGroupCollapseCommand {
  kind: "setOutlineGroupCollapsed";
  axis: WorksheetOutlineAxis;
  groupId: string;
  collapsed: boolean;
}

export interface GridOutlineControlsSource {
  rowGroups?: readonly WorksheetOutlineGroup[];
  columnGroups?: readonly WorksheetOutlineGroup[];
  dispatchCommand: (command: GridOutlineGroupCollapseCommand) => boolean;
}

export interface GridOutlineControlViewModel
  extends GridOverlayViewModelBase<"outline-control"> {
  axis: WorksheetOutlineAxis;
  collapsed: boolean;
  command: GridOutlineGroupCollapseCommand;
  end: number;
  groupId: string;
  level: number;
  rect: LayoutRect;
  start: number;
}

export interface GridOutlineControlsViewModel
  extends GridOverlayViewModelBase<"outline-controls"> {
  controls: readonly GridOutlineControlViewModel[];
  dispatchCommand: (command: GridOutlineGroupCollapseCommand) => boolean;
}

export function createGridOutlineControlsViewModel({
  layout,
  renderTransaction,
  source,
}: {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source?: GridOutlineControlsSource;
}): GridOutlineControlsViewModel {
  const dispatchCommand = source?.dispatchCommand ?? (() => false);
  const controls = source
    ? [
        ...createAxisOutlineControls(
          "row",
          source.rowGroups ?? [],
          layout,
          renderTransaction,
        ),
        ...createAxisOutlineControls(
          "column",
          source.columnGroups ?? [],
          layout,
          renderTransaction,
        ),
      ]
    : [];
  return {
    controls,
    dispatchCommand,
    id: "outline-controls",
    kind: "outline-controls",
  };
}

function createAxisOutlineControls(
  axis: WorksheetOutlineAxis,
  groups: readonly WorksheetOutlineGroup[],
  layout: GridLayoutMetrics,
  renderTransaction: GridRenderTransaction,
): GridOutlineControlViewModel[] {
  const boundaries = axis === "row"
    ? layout.rowBoundaries
    : layout.columnBoundaries;
  const limit = Math.max(0, boundaries.length - 1);
  const panes = axis === "row"
    ? renderTransaction.rowHeaderPanes
    : renderTransaction.columnHeaderPanes;

  return groups.flatMap((group): GridOutlineControlViewModel[] => {
    const anchor = findOutlineControlAnchor(group, boundaries, limit);
    if (anchor === null) return [];
    const pane = panes.find((candidate) => (
      anchor >= candidate.window.start && anchor <= candidate.window.end
    ));
    if (!pane) return [];
    const rect = createOutlineControlRect(
      axis,
      anchor,
      getWorksheetOutlineGroupLevel(group, groups),
      boundaries,
      pane,
      renderTransaction,
    );
    if (!rect) return [];
    return [{
      axis,
      collapsed: group.collapsed,
      command: {
        kind: "setOutlineGroupCollapsed",
        axis,
        groupId: group.id,
        collapsed: !group.collapsed,
      },
      end: group.end,
      groupId: group.id,
      id: `outline-control:${axis}:${group.id}`,
      kind: "outline-control",
      level: getWorksheetOutlineGroupLevel(group, groups),
      rect,
      start: group.start,
    }];
  });
}

function findOutlineControlAnchor(
  group: WorksheetOutlineGroup,
  boundaries: readonly number[],
  limit: number,
): number | null {
  const after = group.end + 1;
  if (after < limit && isAxisIndexVisible(boundaries, after)) return after;
  const before = group.start - 1;
  if (before >= 0 && isAxisIndexVisible(boundaries, before)) return before;
  return null;
}

function isAxisIndexVisible(boundaries: readonly number[], index: number): boolean {
  return (boundaries[index + 1] ?? 0) > (boundaries[index] ?? 0);
}

function createOutlineControlRect(
  axis: WorksheetOutlineAxis,
  anchor: number,
  level: number,
  boundaries: readonly number[],
  pane: AxisHeaderRenderPane,
  renderTransaction: GridRenderTransaction,
): LayoutRect | null {
  const start = boundaries[anchor];
  const end = boundaries[anchor + 1];
  if (start === undefined || end === undefined || end <= start) return null;
  const center = pane.axis === "row"
    ? pane.viewportRect.top + ((start + end) / 2) - pane.sheetOffset
    : pane.viewportRect.left + ((start + end) / 2) - pane.sheetOffset;
  const trackOffset = OUTLINE_CONTROL_GAP
    + ((level - 1) * (OUTLINE_CONTROL_SIZE + OUTLINE_CONTROL_GAP));
  const rect = axis === "row"
    ? {
        left: Math.min(
          trackOffset,
          renderTransaction.cornerHeaderRect.width - OUTLINE_CONTROL_SIZE - OUTLINE_CONTROL_GAP,
        ),
        top: center - (OUTLINE_CONTROL_SIZE / 2),
        width: OUTLINE_CONTROL_SIZE,
        height: OUTLINE_CONTROL_SIZE,
      }
    : {
        left: center - (OUTLINE_CONTROL_SIZE / 2),
        top: Math.min(
          trackOffset,
          renderTransaction.cornerHeaderRect.height - OUTLINE_CONTROL_SIZE - OUTLINE_CONTROL_GAP,
        ),
        width: OUTLINE_CONTROL_SIZE,
        height: OUTLINE_CONTROL_SIZE,
      };
  if (!intersects(rect, pane.viewportRect)) return null;
  return {
    ...rect,
    left: rect.left - renderTransaction.sheetSurfaceRect.left,
    top: rect.top - renderTransaction.sheetSurfaceRect.top,
  };
}

function intersects(left: LayoutRect, right: LayoutRect): boolean {
  return left.left < right.left + right.width
    && left.left + left.width > right.left
    && left.top < right.top + right.height
    && left.top + left.height > right.top;
}
