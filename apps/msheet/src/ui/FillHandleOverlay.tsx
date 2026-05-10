import type { MouseEvent as ReactMouseEvent } from "react";
import { AutofillPreviewOverlay } from "./AutofillPreviewOverlay";
import { SelectionOutlineOverlay, type SelectionOutlineFrame } from "./SelectionOutlineOverlay";
import { SpillOutlineOverlay } from "./SpillOutlineOverlay";
import type { AutofillPlan } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics, LayoutRect } from "./spreadsheet-ui-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import {
  FILL_HANDLE_SIZE,
  PREVIEW_BORDER_WIDTH,
  getOutlineFrame,
  getSelectionOutlineFrames,
  getSpillOutlineFrame,
  type FillHandleOutlineFrame,
} from "./fill-handle-overlay-model";
import {
  getSheetOverlayRenderGeometry,
  type GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";

interface FillHandleOverlayProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  preview: AutofillPlan | null;
  renderTransaction: GridRenderTransaction;
  viewport: GridViewportState;
  onHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}

export function FillHandleOverlay({
  freeze,
  layout,
  preview,
  renderTransaction,
  viewport,
  onHandleMouseDown,
}: FillHandleOverlayProps) {
  const {
    editingCell,
    selection,
    spillAnchor,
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
  const spillFrame = adjustNullableOutlineFrame(
    getSpillOutlineFrame(layout, selection, spillAnchor),
    renderTransaction,
  );
  const previewBounds = canAutofill ? preview?.expanded ?? null : null;
  const previewFrame = previewBounds
    ? adjustNullableOutlineFrame(getOutlineFrame(layout, previewBounds, PREVIEW_BORDER_WIDTH), renderTransaction)
    : null;

  return (
    <>
      <AutofillPreviewOverlay frame={previewFrame} />
      <SelectionOutlineOverlay frames={outlineFrames} />
      <SpillOutlineOverlay frame={spillFrame} />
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

function FillHandle({
  frame,
  rect,
  onHandleMouseDown,
}: {
  frame: SelectionOutlineFrame;
  rect: LayoutRect;
  onHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}) {
  const stickyX = frame.stickyX === true;
  const stickyY = frame.stickyY === true;
  const handle = (
    <div
      className="absolute z-[12] shadow-sm"
      data-testid="fill-handle"
      style={{
        left: `${stickyX ? rect.left - (frame.stickyLeftOffset ?? 0) : rect.left}px`,
        top: `${stickyY ? rect.top - (frame.stickyTopOffset ?? 0) : rect.top}px`,
        width: `${rect.width}px`,
        height: `${rect.height}px`,
        backgroundColor: "#1a73e8",
        boxShadow: "0 0 0 1px #ffffff",
        cursor: "crosshair",
      }}
      onPointerDownCapture={(event) => {
        event.stopPropagation();
      }}
      onMouseDown={onHandleMouseDown}
      title="Drag to fill"
    />
  );

  if (!stickyX && !stickyY) return handle;

  return (
    <div
      className="sticky"
      style={{
        left: stickyX ? `${ROW_HEADER_WIDTH}px` : undefined,
        top: stickyY ? `${COL_HEADER_HEIGHT}px` : undefined,
        width: 0,
        height: 0,
        zIndex: 12,
      }}
    >
      {handle}
    </div>
  );
}

function adjustNullableOutlineFrame(
  frame: FillHandleOutlineFrame | null,
  renderTransaction: GridRenderTransaction,
): SelectionOutlineFrame | null {
  return frame ? adjustOutlineFrame(frame, renderTransaction) : null;
}

function adjustOutlineFrame(
  frame: FillHandleOutlineFrame,
  renderTransaction: GridRenderTransaction,
): SelectionOutlineFrame | null {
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
