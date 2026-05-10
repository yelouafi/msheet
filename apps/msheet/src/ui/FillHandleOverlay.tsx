import type { MouseEvent as ReactMouseEvent } from "react";
import { AutofillPreviewOverlay } from "./AutofillPreviewOverlay";
import { SelectionOutlineOverlay, type SelectionOutlineFrame } from "./SelectionOutlineOverlay";
import { SpillOutlineOverlay } from "./SpillOutlineOverlay";
import type { AutofillPlan } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics, LayoutRect } from "./spreadsheet-ui-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import {
  getPaneAdjustedRect,
  type FreezePaneMetrics,
} from "./freeze-pane-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import {
  FILL_HANDLE_SIZE,
  PREVIEW_BORDER_WIDTH,
  getOutlineFrame,
  getSelectionOutlineFrames,
  getSpillOutlineFrame,
  type FillHandleOutlineFrame,
} from "./fill-handle-overlay-model";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";

interface FillHandleOverlayProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  preview: AutofillPlan | null;
  viewport: GridViewportState;
  onHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}

export function FillHandleOverlay({
  freeze,
  layout,
  preview,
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

  const outlineFrames = getSelectionOutlineFrames(layout, selection).map((frame) => ({
    ...adjustOutlineFrame(frame, viewport, freeze),
    clipBounds: getScrolledViewportClipBounds(viewport, freeze, frame.rect),
  }));
  const primaryFrame = outlineFrames[outlineFrames.length - 1] ?? null;
  const fillHandleRect = primaryFrame ? getFillHandleRect(primaryFrame.rect) : null;
  const visibleFillHandleRect =
    fillHandleRect && isRectVisibleWithinClipBounds(fillHandleRect, primaryFrame?.clipBounds)
      ? fillHandleRect
      : null;
  const spillFrame = adjustNullableOutlineFrame(
    getSpillOutlineFrame(layout, selection, spillAnchor),
    viewport,
    freeze,
  );
  const previewBounds = canAutofill ? preview?.expanded ?? null : null;
  const previewFrame = previewBounds
    ? adjustNullableOutlineFrame(getOutlineFrame(layout, previewBounds, PREVIEW_BORDER_WIDTH), viewport, freeze)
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
  viewport: Pick<GridViewportState, "scrollLeft" | "scrollTop">,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): FillHandleOutlineFrame | null {
  return frame ? adjustOutlineFrame(frame, viewport, freeze) : null;
}

function adjustOutlineFrame(
  frame: FillHandleOutlineFrame,
  viewport: Pick<GridViewportState, "scrollLeft" | "scrollTop">,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): SelectionOutlineFrame {
  const stickyX = isRectInFrozenAxis(frame.rect.left, frame.rect.width, freeze.width);
  const stickyY = isRectInFrozenAxis(frame.rect.top, frame.rect.height, freeze.height);

  return {
    rect: getPaneAdjustedRect(frame.rect, viewport, freeze),
    sides: {
      top: adjustNullableRect(frame.sides.top, viewport, freeze),
      right: adjustNullableRect(frame.sides.right, viewport, freeze),
      bottom: adjustNullableRect(frame.sides.bottom, viewport, freeze),
      left: adjustNullableRect(frame.sides.left, viewport, freeze),
    },
    stickyLeftOffset: stickyX ? viewport.scrollLeft : undefined,
    stickyTopOffset: stickyY ? viewport.scrollTop : undefined,
    stickyX,
    stickyY,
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

function getScrolledViewportClipBounds(
  viewport: GridViewportState,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
  rect: LayoutRect,
): LayoutRect | null {
  if (viewport.scrollLeft <= 0 && viewport.scrollTop <= 0) return null;

  const surfaceWidth = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const surfaceHeight = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  const frozenX = isRectInFrozenAxis(rect.left, rect.width, freeze.width);
  const frozenY = isRectInFrozenAxis(rect.top, rect.height, freeze.height);
  const width = frozenX ? freeze.width : Math.max(0, surfaceWidth - freeze.width);
  const height = frozenY ? freeze.height : Math.max(0, surfaceHeight - freeze.height);
  if (width <= 0 || height <= 0) return null;

  return {
    left: frozenX ? viewport.scrollLeft : viewport.scrollLeft + freeze.width,
    top: frozenY ? viewport.scrollTop : viewport.scrollTop + freeze.height,
    width,
    height,
  };
}

function isRectInFrozenAxis(start: number, size: number, frozenSize: number): boolean {
  if (frozenSize <= 0) return false;
  return start + (size / 2) < frozenSize;
}

function adjustNullableRect(
  rect: LayoutRect | null,
  viewport: Pick<GridViewportState, "scrollLeft" | "scrollTop">,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): LayoutRect | null {
  return rect ? getPaneAdjustedRect(rect, viewport, freeze) : null;
}
