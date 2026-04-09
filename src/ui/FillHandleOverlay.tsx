import { type AutofillPlan } from "../engine/autofill";
import {
  getBoundsLayoutRect,
  type GridLayoutMetrics,
} from "../engine/layout";
import { getSelectionBounds } from "../engine/selection/selection-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  getCenteredStrokeFrameRect,
  rectToStyle,
} from "./layout/sheet-layout";

const HANDLE_SIZE = 6;
const SELECTION_BORDER_WIDTH = 1;
const PREVIEW_BORDER_WIDTH = 2;

interface FillHandleOverlayProps {
  layout: GridLayoutMetrics;
  preview: AutofillPlan | null;
  onHandleMouseDown: (event: React.MouseEvent<HTMLDivElement>) => void;
}

export function FillHandleOverlay({
  layout,
  preview,
  onHandleMouseDown,
}: FillHandleOverlayProps) {
  const selection = useSpreadsheetStore((s) => s.selection);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);

  if (editingCell) return null;

  const source = preview?.source ?? getSelectionBounds(selection);
  const sourceRect = getBoundsLayoutRect(layout, source);
  if (!sourceRect) return null;
  const selectionFrame = getCenteredStrokeFrameRect(sourceRect, SELECTION_BORDER_WIDTH);

  const previewBounds = preview?.expanded ?? null;
  const previewRect = previewBounds ? getBoundsLayoutRect(layout, previewBounds) : null;
  const previewFrame = previewRect
    ? getCenteredStrokeFrameRect(previewRect, PREVIEW_BORDER_WIDTH)
    : null;

  return (
    <>
      {previewRect ? (
        <>
          <div
            className="absolute pointer-events-none z-[7]"
            style={rectToStyle(previewRect)}
          >
            <div
              className="absolute inset-0"
              style={{
                backgroundColor: "rgba(26, 115, 232, 0.06)",
              }}
            />
          </div>
          {previewFrame ? (
            <div
              className="absolute pointer-events-none z-[8]"
              style={rectToStyle(previewFrame)}
            >
              <div
                className="absolute inset-0 border-2 border-dashed"
                style={{
                  borderColor: "#1a73e8",
                }}
              />
            </div>
          ) : null}
        </>
      ) : null}
      <div
        data-testid="selection-outline"
        className="absolute pointer-events-none z-[8]"
        style={rectToStyle(selectionFrame)}
      >
        <div
          className="absolute inset-0 border border-blue-600"
          style={{
            backgroundColor: "transparent",
          }}
        />
      </div>
      <div
        className="absolute z-[9] shadow-sm"
        data-testid="fill-handle"
        style={{
          left: `${sourceRect.left + sourceRect.width - HANDLE_SIZE / 2}px`,
          top: `${sourceRect.top + sourceRect.height - HANDLE_SIZE / 2}px`,
          width: `${HANDLE_SIZE}px`,
          height: `${HANDLE_SIZE}px`,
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
    </>
  );
}
