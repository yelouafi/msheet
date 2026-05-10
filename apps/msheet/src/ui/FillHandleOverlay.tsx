import type { MouseEvent as ReactMouseEvent } from "react";
import { AutofillPreviewOverlay } from "./AutofillPreviewOverlay";
import { SelectionOutlineOverlay } from "./SelectionOutlineOverlay";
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

  const outlineFrames = getSelectionOutlineFrames(layout, selection).map((frame) =>
    adjustOutlineFrame(frame, viewport, freeze)
  );
  const primaryFrame = outlineFrames[outlineFrames.length - 1] ?? null;
  const spillFrame = adjustNullableOutlineFrame(
    getSpillOutlineFrame(layout, selection, spillAnchor),
    viewport,
    freeze,
  );
  const previewBounds = canAutofill ? preview?.expanded ?? null : null;
  const previewFrame = previewBounds
    ? adjustNullableOutlineFrame(getOutlineFrame(layout, previewBounds, PREVIEW_BORDER_WIDTH), viewport, freeze)
    : null;
  const clipBounds = getScrolledViewportClipBounds(viewport);

  return (
    <>
      <AutofillPreviewOverlay frame={previewFrame} />
      <SelectionOutlineOverlay clipBounds={clipBounds} frames={outlineFrames} />
      <SpillOutlineOverlay frame={spillFrame} />
      {canAutofill && primaryFrame ? (
        <div
          className="absolute z-[12] shadow-sm"
          data-testid="fill-handle"
          style={{
            left: `${primaryFrame.rect.left + primaryFrame.rect.width - FILL_HANDLE_SIZE / 2}px`,
            top: `${primaryFrame.rect.top + primaryFrame.rect.height - FILL_HANDLE_SIZE / 2}px`,
            width: `${FILL_HANDLE_SIZE}px`,
            height: `${FILL_HANDLE_SIZE}px`,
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
      ) : null}
    </>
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
): FillHandleOutlineFrame {
  return {
    rect: getPaneAdjustedRect(frame.rect, viewport, freeze),
    sides: {
      top: adjustNullableRect(frame.sides.top, viewport, freeze),
      right: adjustNullableRect(frame.sides.right, viewport, freeze),
      bottom: adjustNullableRect(frame.sides.bottom, viewport, freeze),
      left: adjustNullableRect(frame.sides.left, viewport, freeze),
    },
  };
}

function getScrolledViewportClipBounds(viewport: GridViewportState): LayoutRect | null {
  if (viewport.scrollLeft <= 0 && viewport.scrollTop <= 0) return null;

  const width = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const height = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  if (width <= 0 || height <= 0) return null;

  return {
    left: viewport.scrollLeft,
    top: viewport.scrollTop,
    width,
    height,
  };
}

function adjustNullableRect(
  rect: LayoutRect | null,
  viewport: Pick<GridViewportState, "scrollLeft" | "scrollTop">,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): LayoutRect | null {
  return rect ? getPaneAdjustedRect(rect, viewport, freeze) : null;
}
