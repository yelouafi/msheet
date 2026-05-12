import type { LayoutRect } from "@msheet/grid-layout";
import type { GridViewportScrollSnapshot } from "./grid-client-point";
import {
  createGridRootScrollCommand,
  type GridRootScrollCommand,
} from "./grid-root-scroll-command";
import type { GridRootScrollModel } from "./grid-root-scroll-model";

export type GridRootScrollbarAxis = "horizontal" | "vertical";

export interface GridRootScrollbarModel {
  corner: LayoutRect | null;
  horizontal: GridRootScrollbarAxisModel | null;
  thickness: number;
  vertical: GridRootScrollbarAxisModel | null;
}

export interface GridRootScrollbarAxisModel {
  axis: GridRootScrollbarAxis;
  contentLength: number;
  maxScroll: number;
  scrollOffset: number;
  thumb: LayoutRect;
  thumbLength: number;
  thumbOffset: number;
  track: LayoutRect;
  trackLength: number;
  viewportLength: number;
}

export interface GridRootScrollbarModelInput {
  minThumbLength?: number;
  model: GridRootScrollModel;
  scroll: GridViewportScrollSnapshot;
  thickness?: number;
}

export interface GridRootScrollbarThumbDragInput {
  dragDelta: number;
  scroll: GridViewportScrollSnapshot;
  scrollbar: GridRootScrollbarAxisModel;
}

export interface GridRootScrollbarThumbDragCommandInput
  extends GridRootScrollbarThumbDragInput {}

export interface GridRootScrollbarHitTestInput {
  point: GridRootScrollbarHitTestPoint;
  scrollbarModel: GridRootScrollbarModel;
}

export interface GridRootScrollbarHitTestPoint {
  x: number;
  y: number;
}

export type GridRootScrollbarHit =
  | GridRootScrollbarThumbHit
  | GridRootScrollbarTrackHit;

export interface GridRootScrollbarThumbHit {
  axis: GridRootScrollbarAxis;
  part: "thumb";
  scrollbar: GridRootScrollbarAxisModel;
}

export interface GridRootScrollbarTrackHit {
  axis: GridRootScrollbarAxis;
  part: "track";
  scrollbar: GridRootScrollbarAxisModel;
}

const DEFAULT_GRID_ROOT_SCROLLBAR_THICKNESS = 12;
const DEFAULT_GRID_ROOT_SCROLLBAR_MIN_THUMB_LENGTH = 24;

export function createGridRootScrollbarModel({
  minThumbLength = DEFAULT_GRID_ROOT_SCROLLBAR_MIN_THUMB_LENGTH,
  model,
  scroll,
  thickness = DEFAULT_GRID_ROOT_SCROLLBAR_THICKNESS,
}: GridRootScrollbarModelInput): GridRootScrollbarModel {
  const horizontalVisible = model.maxScrollLeft > 0;
  const verticalVisible = model.maxScrollTop > 0;
  const horizontalTrack = horizontalVisible
    ? createHorizontalTrack(model, thickness, verticalVisible)
    : null;
  const verticalTrack = verticalVisible
    ? createVerticalTrack(model, thickness, horizontalVisible)
    : null;

  return {
    corner: horizontalVisible && verticalVisible
      ? {
        height: thickness,
        left: Math.max(0, model.viewportWidth - thickness),
        top: Math.max(0, model.viewportHeight - thickness),
        width: thickness,
      }
      : null,
    horizontal: horizontalTrack
      ? createGridRootScrollbarAxisModel({
        axis: "horizontal",
        contentLength: model.contentWidth,
        maxScroll: model.maxScrollLeft,
        minThumbLength,
        scrollOffset: scroll.scrollLeft,
        track: horizontalTrack,
        viewportLength: model.viewportWidth,
      })
      : null,
    thickness,
    vertical: verticalTrack
      ? createGridRootScrollbarAxisModel({
        axis: "vertical",
        contentLength: model.contentHeight,
        maxScroll: model.maxScrollTop,
        minThumbLength,
        scrollOffset: scroll.scrollTop,
        track: verticalTrack,
        viewportLength: model.viewportHeight,
      })
      : null,
  };
}

export function resolveGridRootScrollbarThumbDragScroll({
  dragDelta,
  scroll,
  scrollbar,
}: GridRootScrollbarThumbDragInput): GridViewportScrollSnapshot {
  const thumbTravel = scrollbar.trackLength - scrollbar.thumbLength;
  if (scrollbar.maxScroll <= 0 || thumbTravel <= 0) return scroll;

  const nextOffset = clampScrollbarValue(
    scrollbar.scrollOffset + (dragDelta * scrollbar.maxScroll / thumbTravel),
    scrollbar.maxScroll,
  );
  return scrollbar.axis === "horizontal"
    ? {
      scrollLeft: nextOffset,
      scrollTop: scroll.scrollTop,
    }
    : {
      scrollLeft: scroll.scrollLeft,
      scrollTop: nextOffset,
    };
}

export function createGridRootScrollbarThumbDragCommand({
  dragDelta,
  scroll,
  scrollbar,
}: GridRootScrollbarThumbDragCommandInput): GridRootScrollCommand {
  return createGridRootScrollCommand({
    currentScroll: scroll,
    nextScroll: resolveGridRootScrollbarThumbDragScroll({
      dragDelta,
      scroll,
      scrollbar,
    }),
  });
}

export function hitTestGridRootScrollbar({
  point,
  scrollbarModel,
}: GridRootScrollbarHitTestInput): GridRootScrollbarHit | null {
  const verticalHit = hitTestGridRootScrollbarAxis(
    point,
    scrollbarModel.vertical,
  );
  if (verticalHit) return verticalHit;

  return hitTestGridRootScrollbarAxis(point, scrollbarModel.horizontal);
}

function hitTestGridRootScrollbarAxis(
  point: GridRootScrollbarHitTestPoint,
  scrollbar: GridRootScrollbarAxisModel | null,
): GridRootScrollbarHit | null {
  if (!scrollbar || !isPointInRect(point, scrollbar.track)) return null;

  return {
    axis: scrollbar.axis,
    part: isPointInRect(point, scrollbar.thumb) ? "thumb" : "track",
    scrollbar,
  };
}

interface GridRootScrollbarAxisModelInput {
  axis: GridRootScrollbarAxis;
  contentLength: number;
  maxScroll: number;
  minThumbLength: number;
  scrollOffset: number;
  track: LayoutRect;
  viewportLength: number;
}

function createGridRootScrollbarAxisModel({
  axis,
  contentLength,
  maxScroll,
  minThumbLength,
  scrollOffset,
  track,
  viewportLength,
}: GridRootScrollbarAxisModelInput): GridRootScrollbarAxisModel {
  const trackLength = getScrollbarAxisLength(axis, track);
  const thumbLength = getScrollbarThumbLength({
    contentLength,
    minThumbLength,
    trackLength,
    viewportLength,
  });
  const thumbTravel = Math.max(0, trackLength - thumbLength);
  const clampedScrollOffset = clampScrollbarValue(scrollOffset, maxScroll);
  const thumbOffset = maxScroll <= 0
    ? 0
    : thumbTravel * (clampedScrollOffset / maxScroll);

  return {
    axis,
    contentLength,
    maxScroll,
    scrollOffset: clampedScrollOffset,
    thumb: axis === "horizontal"
      ? {
        height: track.height,
        left: track.left + thumbOffset,
        top: track.top,
        width: thumbLength,
      }
      : {
        height: thumbLength,
        left: track.left,
        top: track.top + thumbOffset,
        width: track.width,
      },
    thumbLength,
    thumbOffset,
    track,
    trackLength,
    viewportLength,
  };
}

function createHorizontalTrack(
  model: GridRootScrollModel,
  thickness: number,
  verticalVisible: boolean,
): LayoutRect {
  return {
    height: thickness,
    left: 0,
    top: Math.max(0, model.viewportHeight - thickness),
    width: Math.max(0, model.viewportWidth - (verticalVisible ? thickness : 0)),
  };
}

function createVerticalTrack(
  model: GridRootScrollModel,
  thickness: number,
  horizontalVisible: boolean,
): LayoutRect {
  return {
    height: Math.max(
      0,
      model.viewportHeight - (horizontalVisible ? thickness : 0),
    ),
    left: Math.max(0, model.viewportWidth - thickness),
    top: 0,
    width: thickness,
  };
}

function getScrollbarAxisLength(
  axis: GridRootScrollbarAxis,
  rect: LayoutRect,
): number {
  return axis === "horizontal" ? rect.width : rect.height;
}

function getScrollbarThumbLength({
  contentLength,
  minThumbLength,
  trackLength,
  viewportLength,
}: {
  contentLength: number;
  minThumbLength: number;
  trackLength: number;
  viewportLength: number;
}): number {
  if (contentLength <= 0 || viewportLength <= 0 || trackLength <= 0) return 0;

  return Math.min(
    trackLength,
    Math.max(minThumbLength, trackLength * viewportLength / contentLength),
  );
}

function clampScrollbarValue(value: number, max: number): number {
  if (!Number.isFinite(value)) return 0;
  return Math.max(0, Math.min(value, max));
}

function isPointInRect(
  point: GridRootScrollbarHitTestPoint,
  rect: LayoutRect,
): boolean {
  return point.x >= rect.left
    && point.x <= rect.left + rect.width
    && point.y >= rect.top
    && point.y <= rect.top + rect.height;
}
