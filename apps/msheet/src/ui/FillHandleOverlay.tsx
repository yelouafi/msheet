import type { MouseEvent as ReactMouseEvent } from "react";
import { AutofillPreviewOverlay } from "./AutofillPreviewOverlay";
import { SelectionOutlineOverlay } from "./SelectionOutlineOverlay";
import { SpillOutlineOverlay } from "./SpillOutlineOverlay";
import type { AutofillPlan } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  FILL_HANDLE_SIZE,
  PREVIEW_BORDER_WIDTH,
  getOutlineFrame,
  getSelectionOutlineFrames,
  getSpillOutlineFrame,
} from "./fill-handle-overlay-model";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";

interface FillHandleOverlayProps {
  layout: GridLayoutMetrics;
  preview: AutofillPlan | null;
  onHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}

export function FillHandleOverlay({
  layout,
  preview,
  onHandleMouseDown,
}: FillHandleOverlayProps) {
  const {
    editingCell,
    selection,
    spillAnchor,
  } = useFillHandleOverlayStoreBridge();
  const canAutofill = selection.ranges.length === 1;

  if (editingCell) return null;

  const outlineFrames = getSelectionOutlineFrames(layout, selection);
  const primaryFrame = outlineFrames[outlineFrames.length - 1] ?? null;
  const spillFrame = getSpillOutlineFrame(layout, selection, spillAnchor);
  const previewBounds = canAutofill ? preview?.expanded ?? null : null;
  const previewFrame = previewBounds
    ? getOutlineFrame(layout, previewBounds, PREVIEW_BORDER_WIDTH)
    : null;

  return (
    <>
      <AutofillPreviewOverlay frame={previewFrame} />
      <SelectionOutlineOverlay frames={outlineFrames} />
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
