import type {
  WorksheetOutlineAxis,
  WorksheetOutlineGroup,
} from "@msheet/core/types";
import type { GridLayoutMetrics, LayoutRect } from "@msheet/grid-layout";
import type { GridOverlayViewModelBase } from "./grid-overlay-view-model";
import type {
  AxisHeaderRenderPane,
  GridRenderTransaction,
  RenderSurfaceChrome,
} from "./transaction";

const OUTLINE_CONTROL_SIZE = 14;
const OUTLINE_CONTROL_GAP = 2;
const OUTLINE_BRACKET_CAP_SIZE = 6;
const OUTLINE_BRACKET_WIDTH = 1;
export const GRID_OUTLINE_TRACK_SIZE = 18;

export interface GridOutlineGroupCollapseCommand {
  kind: "setOutlineGroupCollapsed";
  axis: WorksheetOutlineAxis;
  groupId: string;
  collapsed: boolean;
}

export interface GridOutlineSetLevelCommand {
  kind: "setOutlineLevel";
  axis: WorksheetOutlineAxis;
  level: number;
}

export type GridOutlineCommand =
  | GridOutlineGroupCollapseCommand
  | GridOutlineSetLevelCommand;

export interface GridOutlineControlsSource {
  rowGroups?: readonly WorksheetOutlineGroup[];
  columnGroups?: readonly WorksheetOutlineGroup[];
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

export interface GridOutlineBracketViewModel
  extends GridOverlayViewModelBase<"outline-bracket"> {
  axis: WorksheetOutlineAxis;
  groupId: string;
  level: number;
  segments: readonly LayoutRect[];
}

export interface GridOutlineLevelControlViewModel
  extends GridOverlayViewModelBase<"outline-level-control"> {
  axis: WorksheetOutlineAxis;
  command: GridOutlineSetLevelCommand;
  level: number;
  rect: LayoutRect;
  selected: boolean;
}

export interface GridOutlineControlsViewModel
  extends GridOverlayViewModelBase<"outline-controls"> {
  brackets: readonly GridOutlineBracketViewModel[];
  controls: readonly GridOutlineControlViewModel[];
  levelControls: readonly GridOutlineLevelControlViewModel[];
}

interface OutlineControlCandidate {
  axis: WorksheetOutlineAxis;
  center: number;
  group: WorksheetOutlineGroup;
  level: number;
  pane: AxisHeaderRenderPane;
}

interface OutlineGroupGeometry {
  axis: WorksheetOutlineAxis;
  end: number;
  group: WorksheetOutlineGroup;
  level: number;
  start: number;
}

interface AxisOutlineViewModels {
  brackets: GridOutlineBracketViewModel[];
  controls: GridOutlineControlViewModel[];
  levelControls: GridOutlineLevelControlViewModel[];
}

export function resolveGridOutlineChrome(
  chrome: RenderSurfaceChrome,
  rowGroups: readonly WorksheetOutlineGroup[],
  columnGroups: readonly WorksheetOutlineGroup[],
): RenderSurfaceChrome {
  if (chrome.rowHeaderWidth <= 0 && chrome.columnHeaderHeight <= 0) return chrome;
  const rowDepth = getOutlineDepth(rowGroups);
  const columnDepth = getOutlineDepth(columnGroups);
  const rowOutlineGutterWidth = chrome.rowOutlineGutterWidth
    ?? (rowDepth > 0 ? (rowDepth + 1) * GRID_OUTLINE_TRACK_SIZE : 0);
  const columnOutlineGutterHeight = chrome.columnOutlineGutterHeight
    ?? (columnDepth > 0 ? (columnDepth + 1) * GRID_OUTLINE_TRACK_SIZE : 0);
  if (rowOutlineGutterWidth === 0 && columnOutlineGutterHeight === 0) {
    return chrome;
  }

  return {
    ...chrome,
    columnHeaderHeight: chrome.columnHeaderHeight
      + (chrome.columnOutlineGutterHeight === undefined
        ? columnOutlineGutterHeight
        : 0),
    columnOutlineGutterHeight,
    rowHeaderWidth: chrome.rowHeaderWidth
      + (chrome.rowOutlineGutterWidth === undefined
        ? rowOutlineGutterWidth
        : 0),
    rowOutlineGutterWidth,
  };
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
  const chrome = renderTransaction.chrome;
  if (
    chrome
    && chrome.columnHeaderHeight <= 0
    && chrome.rowHeaderWidth <= 0
  ) {
    return {
      brackets: [],
      controls: [],
      id: "outline-controls",
      kind: "outline-controls",
      levelControls: [],
    };
  }
  const row = createAxisOutlineViewModels(
    "row",
    source?.rowGroups ?? [],
    layout,
    renderTransaction,
  );
  const column = createAxisOutlineViewModels(
    "column",
    source?.columnGroups ?? [],
    layout,
    renderTransaction,
  );
  return {
    brackets: [...row.brackets, ...column.brackets],
    controls: [...row.controls, ...column.controls],
    id: "outline-controls",
    kind: "outline-controls",
    levelControls: [...row.levelControls, ...column.levelControls],
  };
}

/** Outline groups are laminar. One sorted traversal supplies depth, ancestor
 * visibility and the selected threshold without pairwise containment scans. */
function analyzeOutline(groups: readonly WorksheetOutlineGroup[]) {
  const stack: {group: WorksheetOutlineGroup; hidden: boolean}[] = [];
  const levels = new Map<string, number>(), hidden = new Set<string>();
  let depth = 0, firstLevel = 1, lastLevel = Number.POSITIVE_INFINITY;
  for (const group of [...groups].sort((a, b) => a.start - b.start || b.end - a.end)) {
    while (stack.length && stack.at(-1)!.group.end < group.end) stack.pop();
    const level = stack.length + 1, parent = stack.at(-1);
    const concealed = !!parent && (parent.hidden || parent.group.collapsed);
    levels.set(group.id, level); if (concealed) hidden.add(group.id);
    stack.push({group, hidden: concealed}); depth = Math.max(depth, level);
    if (group.collapsed) lastLevel = Math.min(lastLevel, level);
    else firstLevel = Math.max(firstLevel, level + 1);
  }
  return {levels, hidden, depth, selectedLevel: firstLevel <= lastLevel ? firstLevel : null};
}

function getOutlineDepth(groups: readonly WorksheetOutlineGroup[]): number {
  return analyzeOutline(groups).depth;
}

function createAxisOutlineViewModels(
  axis: WorksheetOutlineAxis,
  groups: readonly WorksheetOutlineGroup[],
  layout: GridLayoutMetrics,
  renderTransaction: GridRenderTransaction,
): AxisOutlineViewModels {
  if (groups.length === 0) {
    return { brackets: [], controls: [], levelControls: [] };
  }
  const analysis = analyzeOutline(groups);
  const boundaries = axis === "row"
    ? layout.rowBoundaries
    : layout.columnBoundaries;
  const panes = axis === "row"
    ? renderTransaction.rowHeaderPanes
    : renderTransaction.columnHeaderPanes;
  const frozenCount = axis === "row"
    ? renderTransaction.freeze.frozenRows
    : renderTransaction.freeze.frozenColumns;
  const geometries = groups.flatMap((group): OutlineGroupGeometry[] => {
    if (analysis.hidden.has(group.id)) return [];
    const end = boundaries[Math.min(group.end + 1, boundaries.length - 1)];
    const start = boundaries[Math.min(group.start, boundaries.length - 1)];
    if (end === undefined || start === undefined) return [];
    return [{
      axis,
      end,
      group,
      level: analysis.levels.get(group.id)!,
      start,
    }];
  });
  const candidates = geometries.flatMap((geometry): OutlineControlCandidate[] => {
    const placement = resolveOutlineControlPlacement(
      geometry,
      panes,
      frozenCount,
    );
    return placement ? [{ ...geometry, ...placement }] : [];
  });

  return {
    brackets: createAxisOutlineBrackets(
      geometries,
      panes,
      renderTransaction,
    ),
    controls: placeOutlineControlCandidates(candidates, renderTransaction),
    levelControls: createOutlineLevelControls(
      axis,
      analysis,
      renderTransaction,
    ),
  };
}

function placeOutlineControlCandidates(
  candidates: readonly OutlineControlCandidate[],
  renderTransaction: GridRenderTransaction,
): GridOutlineControlViewModel[] {
  const placements = new Map<string, number>();
  const tracks = new Map<string, OutlineControlCandidate[]>();
  for (const candidate of candidates) {
    const key = `${candidate.axis}:${candidate.pane.frozen}:${candidate.level}`;
    const track = tracks.get(key) ?? [];
    track.push(candidate);
    tracks.set(key, track);
  }

  for (const track of tracks.values()) {
    const axis = track[0]!.axis;
    const pane = track[0]!.pane;
    const min = getPaneAxisStart(axis, pane) + OUTLINE_CONTROL_GAP;
    const max = getPaneAxisStart(axis, pane)
      + getPaneAxisSize(axis, pane)
      - OUTLINE_CONTROL_SIZE
      - OUTLINE_CONTROL_GAP;
    const ordered = [...track].sort((left, right) => (
      left.center - right.center
      || left.group.start - right.group.start
      || left.group.end - right.group.end
      || left.group.id.localeCompare(right.group.id)
    ));
    const starts: number[] = [];
    for (let index = 0; index < ordered.length; index += 1) {
      const desired = ordered[index]!.center - (OUTLINE_CONTROL_SIZE / 2);
      const previousEnd = index === 0
        ? min
        : starts[index - 1]! + OUTLINE_CONTROL_SIZE + OUTLINE_CONTROL_GAP;
      starts.push(Math.max(min, desired, previousEnd));
    }
    for (let index = starts.length - 1; index >= 0; index -= 1) {
      const nextStart = index === starts.length - 1
        ? max
        : starts[index + 1]! - OUTLINE_CONTROL_SIZE - OUTLINE_CONTROL_GAP;
      starts[index] = Math.min(starts[index]!, nextStart);
    }
    for (let index = 0; index < ordered.length; index += 1) {
      placements.set(getCandidateKey(ordered[index]!), Math.max(min, starts[index]!));
    }
  }

  return candidates.map((candidate) => {
    const axisStart = placements.get(getCandidateKey(candidate))
      ?? candidate.center - (OUTLINE_CONTROL_SIZE / 2);
    const trackStart = OUTLINE_CONTROL_GAP
      + ((candidate.level - 1) * GRID_OUTLINE_TRACK_SIZE);
    const absoluteRect = candidate.axis === "row"
      ? {
          left: trackStart,
          top: axisStart,
          width: OUTLINE_CONTROL_SIZE,
          height: OUTLINE_CONTROL_SIZE,
        }
      : {
          left: axisStart,
          top: trackStart,
          width: OUTLINE_CONTROL_SIZE,
          height: OUTLINE_CONTROL_SIZE,
        };
    const { group } = candidate;
    return {
      axis: candidate.axis,
      collapsed: group.collapsed,
      command: {
        kind: "setOutlineGroupCollapsed",
        axis: candidate.axis,
        groupId: group.id,
        collapsed: !group.collapsed,
      },
      end: group.end,
      groupId: group.id,
      id: `outline-control:${candidate.axis}:${group.id}`,
      kind: "outline-control",
      level: candidate.level,
      rect: toSheetSurfaceRect(absoluteRect, renderTransaction),
      start: group.start,
    };
  });
}

function resolveOutlineControlPlacement(
  geometry: OutlineGroupGeometry,
  panes: readonly AxisHeaderRenderPane[],
  frozenCount: number,
): Pick<OutlineControlCandidate, "center" | "pane"> | null {
  const preferredFrozen = frozenCount > 0 && geometry.group.end < frozenCount;
  const preferredPane = panes.find((pane) => pane.frozen === preferredFrozen);
  if (preferredPane) {
    const center = getPaneScreenCoordinate(
      geometry.axis,
      preferredPane,
      geometry.end,
    );
    return isOutlineControlCenterVisible(geometry.axis, preferredPane, center)
      ? { center, pane: preferredPane }
      : null;
  }

  if (!preferredFrozen) return null;
  for (const pane of panes) {
    const center = getPaneScreenCoordinate(geometry.axis, pane, geometry.end);
    if (isOutlineControlCenterVisible(geometry.axis, pane, center)) {
      return { center, pane };
    }
  }
  return null;
}

function isOutlineControlCenterVisible(
  axis: WorksheetOutlineAxis,
  pane: AxisHeaderRenderPane,
  center: number,
): boolean {
  const paneStart = getPaneAxisStart(axis, pane);
  const paneEnd = paneStart + getPaneAxisSize(axis, pane);
  return center >= paneStart - OUTLINE_CONTROL_SIZE
    && center <= paneEnd + OUTLINE_CONTROL_SIZE;
}

function createAxisOutlineBrackets(
  geometries: readonly OutlineGroupGeometry[],
  panes: readonly AxisHeaderRenderPane[],
  renderTransaction: GridRenderTransaction,
): GridOutlineBracketViewModel[] {
  return geometries.flatMap((geometry): GridOutlineBracketViewModel[] => {
    const trackCenter = OUTLINE_CONTROL_GAP
      + ((geometry.level - 1) * GRID_OUTLINE_TRACK_SIZE)
      + (OUTLINE_CONTROL_SIZE / 2);
    const segments = panes.flatMap((pane) => createOutlineBracketPaneSegments(
      geometry,
      pane,
      trackCenter,
      renderTransaction,
    ));
    return segments.length > 0
      ? [{
          axis: geometry.axis,
          groupId: geometry.group.id,
          id: `outline-bracket:${geometry.axis}:${geometry.group.id}`,
          kind: "outline-bracket",
          level: geometry.level,
          segments,
        }]
      : [];
  });
}

function createOutlineBracketPaneSegments(
  geometry: OutlineGroupGeometry,
  pane: AxisHeaderRenderPane,
  trackCenter: number,
  renderTransaction: GridRenderTransaction,
): LayoutRect[] {
  const paneStart = getPaneAxisStart(geometry.axis, pane);
  const paneEnd = paneStart + getPaneAxisSize(geometry.axis, pane);
  const rawStart = getPaneScreenCoordinate(geometry.axis, pane, geometry.start);
  const rawEnd = getPaneScreenCoordinate(geometry.axis, pane, geometry.end);
  if (rawEnd <= paneStart || rawStart >= paneEnd) return [];

  const visibleStart = Math.max(paneStart, rawStart);
  const visibleEnd = Math.min(paneEnd, rawEnd);
  const absoluteSegments: LayoutRect[] = geometry.axis === "row"
    ? [{
        left: trackCenter - (OUTLINE_BRACKET_WIDTH / 2),
        top: visibleStart,
        width: OUTLINE_BRACKET_WIDTH,
        height: Math.max(OUTLINE_BRACKET_WIDTH, visibleEnd - visibleStart),
      }]
    : [{
        left: visibleStart,
        top: trackCenter - (OUTLINE_BRACKET_WIDTH / 2),
        width: Math.max(OUTLINE_BRACKET_WIDTH, visibleEnd - visibleStart),
        height: OUTLINE_BRACKET_WIDTH,
      }];
  if (rawStart >= paneStart && rawStart <= paneEnd) {
    absoluteSegments.push(geometry.axis === "row"
      ? {
          left: trackCenter,
          top: rawStart - (OUTLINE_BRACKET_WIDTH / 2),
          width: OUTLINE_BRACKET_CAP_SIZE,
          height: OUTLINE_BRACKET_WIDTH,
        }
      : {
          left: rawStart - (OUTLINE_BRACKET_WIDTH / 2),
          top: trackCenter,
          width: OUTLINE_BRACKET_WIDTH,
          height: OUTLINE_BRACKET_CAP_SIZE,
        });
  }
  return absoluteSegments.map((rect) => toSheetSurfaceRect(rect, renderTransaction));
}

function createOutlineLevelControls(
  axis: WorksheetOutlineAxis,
  analysis: ReturnType<typeof analyzeOutline>,
  renderTransaction: GridRenderTransaction,
): GridOutlineLevelControlViewModel[] {
  const {depth, selectedLevel} = analysis;
  const chrome = renderTransaction.chrome;
  const rowOutlineGutterWidth = chrome?.rowOutlineGutterWidth ?? 0;
  const columnOutlineGutterHeight = chrome?.columnOutlineGutterHeight ?? 0;

  return Array.from({ length: depth + 1 }, (_, index) => {
    const level = index + 1;
    const absoluteRect = axis === "row"
      ? {
          left: OUTLINE_CONTROL_GAP + (index * GRID_OUTLINE_TRACK_SIZE),
          top: columnOutlineGutterHeight + OUTLINE_CONTROL_GAP,
          width: OUTLINE_CONTROL_SIZE,
          height: OUTLINE_CONTROL_SIZE,
        }
      : {
          left: rowOutlineGutterWidth + OUTLINE_CONTROL_GAP,
          top: OUTLINE_CONTROL_GAP + (index * GRID_OUTLINE_TRACK_SIZE),
          width: OUTLINE_CONTROL_SIZE,
          height: OUTLINE_CONTROL_SIZE,
        };
    return {
      axis,
      command: { kind: "setOutlineLevel", axis, level },
      id: `outline-level:${axis}:${level}`,
      kind: "outline-level-control",
      level,
      rect: toSheetSurfaceRect(absoluteRect, renderTransaction),
      selected: selectedLevel === level,
    };
  });
}

function toSheetSurfaceRect(
  rect: LayoutRect,
  renderTransaction: GridRenderTransaction,
): LayoutRect {
  return {
    ...rect,
    left: rect.left - renderTransaction.sheetSurfaceRect.left,
    top: rect.top - renderTransaction.sheetSurfaceRect.top,
  };
}

function getCandidateKey(candidate: OutlineControlCandidate): string {
  return `${candidate.axis}:${candidate.group.id}`;
}

function getPaneAxisStart(
  axis: WorksheetOutlineAxis,
  pane: AxisHeaderRenderPane,
): number {
  return axis === "row" ? pane.viewportRect.top : pane.viewportRect.left;
}

function getPaneScreenCoordinate(
  axis: WorksheetOutlineAxis,
  pane: AxisHeaderRenderPane,
  sheetCoordinate: number,
): number {
  return getPaneAxisStart(axis, pane) + sheetCoordinate - pane.sheetOffset;
}

function getPaneAxisSize(
  axis: WorksheetOutlineAxis,
  pane: AxisHeaderRenderPane,
): number {
  return axis === "row" ? pane.viewportRect.height : pane.viewportRect.width;
}
