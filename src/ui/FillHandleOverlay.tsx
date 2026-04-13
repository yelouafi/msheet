import { type AutofillPlan } from "../engine/autofill";
import {
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
} from "../engine/layout";
import { getSelectionBounds } from "../engine/selection/selection-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  coverGridSeamStrokeRect,
  rectToStyle,
  snapThinStrokeRect,
} from "./layout/sheet-layout";

const HANDLE_SIZE = 6;
const SELECTION_BORDER_WIDTH = 1;
const PREVIEW_BORDER_WIDTH = 2;

function getDashedSideStyle(
  sideRect: { left: number; top: number; width: number; height: number },
  frameRect: { left: number; top: number; width: number; height: number },
  axis: "horizontal" | "vertical",
) {
  const snappedSideRect = snapThinStrokeRect(coverGridSeamStrokeRect(sideRect, axis), axis);

  return {
    ...rectToStyle({
      left: snappedSideRect.left - frameRect.left,
      top: snappedSideRect.top - frameRect.top,
      width: snappedSideRect.width,
      height: snappedSideRect.height,
    }),
    backgroundImage: axis === "horizontal"
      ? "repeating-linear-gradient(90deg, #2563eb 0 6px, transparent 6px 10px)"
      : "repeating-linear-gradient(180deg, #2563eb 0 6px, transparent 6px 10px)",
    backgroundRepeat: "repeat",
  } as const;
}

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
  const selectionSides = {
    top: getBoundsSideLayoutRect(layout, source, "top", SELECTION_BORDER_WIDTH),
    right: getBoundsSideLayoutRect(layout, source, "right", SELECTION_BORDER_WIDTH),
    bottom: getBoundsSideLayoutRect(layout, source, "bottom", SELECTION_BORDER_WIDTH),
    left: getBoundsSideLayoutRect(layout, source, "left", SELECTION_BORDER_WIDTH),
  };

  const previewBounds = preview?.expanded ?? null;
  const previewRect = previewBounds ? getBoundsLayoutRect(layout, previewBounds) : null;
  const previewFrame = previewBounds && previewRect ? {
    top: getBoundsSideLayoutRect(layout, previewBounds, "top", PREVIEW_BORDER_WIDTH),
    right: getBoundsSideLayoutRect(layout, previewBounds, "right", PREVIEW_BORDER_WIDTH),
    bottom: getBoundsSideLayoutRect(layout, previewBounds, "bottom", PREVIEW_BORDER_WIDTH),
    left: getBoundsSideLayoutRect(layout, previewBounds, "left", PREVIEW_BORDER_WIDTH),
  } : null;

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
              className="absolute pointer-events-none z-[8] overflow-visible"
              style={rectToStyle(previewRect)}
            >
              {previewFrame.top ? (
                <div
                  className="absolute"
                  style={getDashedSideStyle(previewFrame.top, previewRect, "horizontal")}
                />
              ) : null}
              {previewFrame.right ? (
                <div
                  className="absolute"
                  style={getDashedSideStyle(previewFrame.right, previewRect, "vertical")}
                />
              ) : null}
              {previewFrame.bottom ? (
                <div
                  className="absolute"
                  style={getDashedSideStyle(previewFrame.bottom, previewRect, "horizontal")}
                />
              ) : null}
              {previewFrame.left ? (
                <div
                  className="absolute"
                  style={getDashedSideStyle(previewFrame.left, previewRect, "vertical")}
                />
              ) : null}
            </div>
          ) : null}
        </>
      ) : null}
      <div
        data-testid="selection-outline"
        className="absolute pointer-events-none z-[11] overflow-visible"
        style={rectToStyle(sourceRect)}
      >
        {selectionSides.top ? (
          <div
            data-selection-side="top"
            className="absolute bg-blue-600"
            style={rectToStyle((() => {
              const snapped = snapThinStrokeRect(selectionSides.top, "horizontal");
              const covered = coverGridSeamStrokeRect(snapped, "horizontal");
              return {
                left: covered.left - sourceRect.left,
                top: covered.top - sourceRect.top,
                width: covered.width,
                height: covered.height,
              };
            })())}
          />
        ) : null}
        {selectionSides.right ? (
          <div
            data-selection-side="right"
            className="absolute bg-blue-600"
            style={rectToStyle((() => {
              const snapped = snapThinStrokeRect(selectionSides.right, "vertical");
              const covered = coverGridSeamStrokeRect(snapped, "vertical");
              return {
                left: covered.left - sourceRect.left,
                top: covered.top - sourceRect.top,
                width: covered.width,
                height: covered.height,
              };
            })())}
          />
        ) : null}
        {selectionSides.bottom ? (
          <div
            data-selection-side="bottom"
            className="absolute bg-blue-600"
            style={rectToStyle((() => {
              const snapped = snapThinStrokeRect(selectionSides.bottom, "horizontal");
              const covered = coverGridSeamStrokeRect(snapped, "horizontal");
              return {
                left: covered.left - sourceRect.left,
                top: covered.top - sourceRect.top,
                width: covered.width,
                height: covered.height,
              };
            })())}
          />
        ) : null}
        {selectionSides.left ? (
          <div
            data-selection-side="left"
            className="absolute bg-blue-600"
            style={rectToStyle((() => {
              const snapped = snapThinStrokeRect(selectionSides.left, "vertical");
              const covered = coverGridSeamStrokeRect(snapped, "vertical");
              return {
                left: covered.left - sourceRect.left,
                top: covered.top - sourceRect.top,
                width: covered.width,
                height: covered.height,
              };
            })())}
          />
        ) : null}
      </div>
      <div
        className="absolute z-[12] shadow-sm"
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
