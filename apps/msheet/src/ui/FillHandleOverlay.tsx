import type { MouseEvent as ReactMouseEvent } from "react";
import type { GridLayoutMetrics, LayoutRect } from "./spreadsheet-ui-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import {
  FILL_HANDLE_SIZE,
  getSelectionOutlineFrames,
  type FillHandleOutlineFrame,
} from "./fill-handle-overlay-model";
import {
  getSheetOverlayRenderGeometry,
  type GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { GridStickyPane, getStickyPanePositionStyle } from "./GridStickyPane";

interface FillHandleOverlayProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  viewport: GridViewportState;
  onHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}

interface SelectionHitRegionFrame extends FillHandleOutlineFrame {
  clipBounds?: LayoutRect | null;
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX?: boolean;
  stickyY?: boolean;
}

export function FillHandleOverlay({
  freeze,
  layout,
  renderTransaction,
  viewport,
  onHandleMouseDown,
}: FillHandleOverlayProps) {
  const {
    editingCell,
    selection,
  } = useFillHandleOverlayStoreBridge();
  const canAutofill = selection.ranges.length === 1;

  if (editingCell) return null;

  const outlineFrames = getSelectionOutlineFrames(layout, selection).flatMap((frame) => {
    const adjustedFrame = adjustOutlineFrame(frame, renderTransaction);
    if (!adjustedFrame) return [];

    return [{
      ...adjustedFrame,
      clipBounds: shouldClipOverlay(viewport, freeze) ? adjustedFrame.clipBounds : null,
    }];
  });
  const primaryFrame = outlineFrames[outlineFrames.length - 1] ?? null;
  const fillHandleRect = primaryFrame ? getFillHandleRect(primaryFrame.rect) : null;
  const visibleFillHandleRect =
    fillHandleRect && isRectVisibleWithinClipBounds(fillHandleRect, primaryFrame?.clipBounds)
      ? fillHandleRect
      : null;
  return (
    <>
      <SelectionHitRegionOverlay frames={outlineFrames} />
      {canAutofill && visibleFillHandleRect && primaryFrame ? (
        <FillHandle
          frame={primaryFrame}
          rect={visibleFillHandleRect}
          onHandleMouseDown={onHandleMouseDown}
        />
      ) : null}
    </>
  );
}

function SelectionHitRegionOverlay({
  frames,
}: {
  frames: SelectionHitRegionFrame[];
}) {
  return (
    <>
      {frames.map((frame, index) => (
        <SelectionHitRegion
          key={`${frame.rect.left}:${frame.rect.top}:${frame.rect.width}:${frame.rect.height}:${index}`}
          frame={frame}
          index={index}
          isPrimary={index === frames.length - 1}
        />
      ))}
    </>
  );
}

function SelectionHitRegion({
  frame,
  index,
  isPrimary,
}: {
  frame: SelectionHitRegionFrame;
  index: number;
  isPrimary: boolean;
}) {
  const stickyX = frame.stickyX === true;
  const stickyY = frame.stickyY === true;
  const placement = {
    stickyLeftOffset: frame.stickyLeftOffset,
    stickyTopOffset: frame.stickyTopOffset,
    stickyX,
    stickyY,
  };
  const region = (
    <div
      data-testid={isPrimary ? "selection-hit-region" : undefined}
      data-selection-range-index={index}
      className="absolute pointer-events-none z-[11]"
      style={{
        ...getStickyPanePositionStyle({
          left: frame.rect.left,
          placement,
          top: frame.rect.top,
        }),
        width: `${frame.rect.width}px`,
        height: `${frame.rect.height}px`,
        opacity: 0,
      }}
    />
  );

  return (
    <GridStickyPane
      className="pointer-events-none"
      stickyX={stickyX}
      stickyY={stickyY}
      zIndex={11}
    >
      {region}
    </GridStickyPane>
  );
}

function FillHandle({
  frame,
  rect,
  onHandleMouseDown,
}: {
  frame: SelectionHitRegionFrame;
  rect: LayoutRect;
  onHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}) {
  const stickyX = frame.stickyX === true;
  const stickyY = frame.stickyY === true;
  const placement = {
    stickyLeftOffset: frame.stickyLeftOffset,
    stickyTopOffset: frame.stickyTopOffset,
    stickyX,
    stickyY,
  };
  const handle = (
    <div
      className="absolute z-[12] shadow-sm"
      data-testid="fill-handle"
      style={{
        ...getStickyPanePositionStyle({
          left: rect.left,
          placement,
          top: rect.top,
        }),
        width: `${rect.width}px`,
        height: `${rect.height}px`,
        backgroundColor: "#1a73e8",
        boxShadow: "0 0 0 1px #ffffff",
        cursor: "crosshair",
        opacity: 0,
      }}
      onPointerDownCapture={(event) => {
        event.stopPropagation();
      }}
      onMouseDown={onHandleMouseDown}
      title="Drag to fill"
    />
  );

  return (
    <GridStickyPane
      stickyX={stickyX}
      stickyY={stickyY}
      zIndex={12}
    >
      {handle}
    </GridStickyPane>
  );
}

function adjustOutlineFrame(
  frame: FillHandleOutlineFrame,
  renderTransaction: GridRenderTransaction,
): SelectionHitRegionFrame | null {
  const geometry = getSheetOverlayRenderGeometry(renderTransaction, frame.rect);
  if (!geometry) return null;

  return {
    clipBounds: geometry.clipBounds,
    rect: geometry.rect,
    sides: {
      top: adjustNullableRect(frame.sides.top, renderTransaction, frame.rect),
      right: adjustNullableRect(frame.sides.right, renderTransaction, frame.rect),
      bottom: adjustNullableRect(frame.sides.bottom, renderTransaction, frame.rect),
      left: adjustNullableRect(frame.sides.left, renderTransaction, frame.rect),
    },
    stickyLeftOffset: geometry.stickyLeftOffset,
    stickyTopOffset: geometry.stickyTopOffset,
    stickyX: geometry.stickyX,
    stickyY: geometry.stickyY,
  };
}

function getFillHandleRect(frameRect: LayoutRect): LayoutRect {
  return {
    left: frameRect.left + frameRect.width - FILL_HANDLE_SIZE / 2,
    top: frameRect.top + frameRect.height - FILL_HANDLE_SIZE / 2,
    width: FILL_HANDLE_SIZE,
    height: FILL_HANDLE_SIZE,
  };
}

function isRectVisibleWithinClipBounds(rect: LayoutRect, clipBounds: LayoutRect | null | undefined): boolean {
  if (!clipBounds) return true;
  return (
    rect.left + rect.width > clipBounds.left &&
    rect.left < clipBounds.left + clipBounds.width &&
    rect.top + rect.height > clipBounds.top &&
    rect.top < clipBounds.top + clipBounds.height
  );
}

function shouldClipOverlay(
  viewport: GridViewportState,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): boolean {
  return viewport.scrollLeft > 0 || viewport.scrollTop > 0 || freeze.width > 0 || freeze.height > 0;
}

function adjustNullableRect(
  rect: LayoutRect | null,
  renderTransaction: GridRenderTransaction,
  anchorRect: LayoutRect,
): LayoutRect | null {
  if (!rect) return null;
  return getSheetOverlayRenderGeometry(renderTransaction, rect, { anchorRect })?.rect ?? null;
}
