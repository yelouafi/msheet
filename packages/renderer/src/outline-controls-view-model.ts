import type {
  WorksheetOutlineAxis,
  WorksheetOutlineGroup,
} from "@msheet/core/types";
import {
  containsWorksheetOutlineGroup,
  getWorksheetOutlineGroupLevel,
} from "@msheet/core/worksheet-outline";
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

function getOutlineDepth(groups: readonly WorksheetOutlineGroup[]): number {
  return groups.reduce((depth, group) => (
    Math.max(depth, getWorksheetOutlineGroupLevel(group, groups))
  ), 0);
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
  const boundaries = axis === "row"
    ? layout.rowBoundaries
    : layout.columnBoundaries;
  const panes = axis === "row"
    ? renderTransaction.rowHeaderPanes
    : renderTransaction.columnHeaderPanes;
  const frozenCount = axis === "row"
    ? renderTransaction.freeze.frozenRows
    : renderTransaction.freeze.frozenColumns;
  const candidates = groups.flatMap((group): OutlineControlCandidate[] => {
    if (isHiddenByCollapsedAncestor(group, groups)) return [];
    const boundary = boundaries[Math.min(group.end + 1, boundaries.length - 1)];
    const start = boundaries[Math.min(group.start, boundaries.length - 1)];
    if (boundary === undefined || start === undefined) return [];
    const level = getWorksheetOutlineGroupLevel(group, groups);
    const frozen = frozenCount > 0 && group.end < frozenCount;
    const pane = panes.find((candidate) => candidate.frozen === frozen);
    if (!pane) return [];
    const paneStart = getPaneAxisStart(axis, pane);
    const paneEnd = paneStart + getPaneAxisSize(axis, pane);
    const center = paneStart + boundary - pane.sheetOffset;
    if (
      center < paneStart - OUTLINE_CONTROL_SIZE
      || center > paneEnd + OUTLINE_CONTROL_SIZE
    ) {
      return [];
    }
    return [{
      axis,
      center,
      group,
      level,
      pane,
      start: paneStart + start - pane.sheetOffset,
    }];
  });
  const placed = placeOutlineControlCandidates(candidates, renderTransaction);

  return {
    ...placed,
    levelControls: createOutlineLevelControls(
      axis,
      groups,
      renderTransaction,
    ),
  };
}

function isHiddenByCollapsedAncestor(
  group: WorksheetOutlineGroup,
  groups: readonly WorksheetOutlineGroup[],
): boolean {
  return groups.some((candidate) => (
    candidate.id !== group.id
    && candidate.collapsed
    && containsWorksheetOutlineGroup(candidate, group)
  ));
}

function placeOutlineControlCandidates(
  candidates: readonly OutlineControlCandidate[],
  renderTransaction: GridRenderTransaction,
): Pick<AxisOutlineViewModels, "brackets" | "controls"> {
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

  const controls: GridOutlineControlViewModel[] = [];
  const brackets: GridOutlineBracketViewModel[] = [];
  for (const candidate of candidates) {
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
    controls.push({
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
    });
    brackets.push({
      axis: candidate.axis,
      groupId: group.id,
      id: `outline-bracket:${candidate.axis}:${group.id}`,
      kind: "outline-bracket",
      level: candidate.level,
      segments: createOutlineBracketSegments(
        candidate,
        axisStart + (OUTLINE_CONTROL_SIZE / 2),
        trackStart + (OUTLINE_CONTROL_SIZE / 2),
        renderTransaction,
      ),
    });
  }
  return { brackets, controls };
}

function createOutlineBracketSegments(
  candidate: OutlineControlCandidate,
  controlCenter: number,
  trackCenter: number,
  renderTransaction: GridRenderTransaction,
): LayoutRect[] {
  const paneStart = getPaneAxisStart(candidate.axis, candidate.pane);
  const paneEnd = paneStart + getPaneAxisSize(candidate.axis, candidate.pane);
  const groupStart = Math.max(paneStart, Math.min(paneEnd, candidate.start));
  const lineStart = Math.min(groupStart, controlCenter);
  const lineEnd = Math.max(groupStart, controlCenter);
  const absoluteSegments = candidate.axis === "row"
    ? [
        {
          left: trackCenter - (OUTLINE_BRACKET_WIDTH / 2),
          top: lineStart,
          width: OUTLINE_BRACKET_WIDTH,
          height: Math.max(OUTLINE_BRACKET_WIDTH, lineEnd - lineStart),
        },
        {
          left: trackCenter,
          top: groupStart - (OUTLINE_BRACKET_WIDTH / 2),
          width: OUTLINE_BRACKET_CAP_SIZE,
          height: OUTLINE_BRACKET_WIDTH,
        },
      ]
    : [
        {
          left: lineStart,
          top: trackCenter - (OUTLINE_BRACKET_WIDTH / 2),
          width: Math.max(OUTLINE_BRACKET_WIDTH, lineEnd - lineStart),
          height: OUTLINE_BRACKET_WIDTH,
        },
        {
          left: groupStart - (OUTLINE_BRACKET_WIDTH / 2),
          top: trackCenter,
          width: OUTLINE_BRACKET_WIDTH,
          height: OUTLINE_BRACKET_CAP_SIZE,
        },
      ];
  return absoluteSegments.map((rect) => toSheetSurfaceRect(rect, renderTransaction));
}

function createOutlineLevelControls(
  axis: WorksheetOutlineAxis,
  groups: readonly WorksheetOutlineGroup[],
  renderTransaction: GridRenderTransaction,
): GridOutlineLevelControlViewModel[] {
  const depth = getOutlineDepth(groups);
  const selectedLevel = getSelectedOutlineLevel(groups, depth);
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

function getSelectedOutlineLevel(
  groups: readonly WorksheetOutlineGroup[],
  depth: number,
): number | null {
  for (let level = 1; level <= depth + 1; level += 1) {
    const matches = groups.every((group) => (
      group.collapsed === (getWorksheetOutlineGroupLevel(group, groups) >= level)
    ));
    if (matches) return level;
  }
  return null;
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

function getPaneAxisSize(
  axis: WorksheetOutlineAxis,
  pane: AxisHeaderRenderPane,
): number {
  return axis === "row" ? pane.viewportRect.height : pane.viewportRect.width;
}
