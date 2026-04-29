import { type AutofillPlan } from "@msheet/engine/autofill";
import { cellKey } from "@msheet/engine/core/cell-address";
import {
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
} from "@msheet/engine/layout";
import { normalizeBounds } from "@msheet/engine/merge-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  coverGridSeamStrokeRect,
  rectToStyle,
  snapThinStrokeRect,
} from "./layout/sheet-layout";

const HANDLE_SIZE = 6;
const SELECTION_BORDER_WIDTH = 1;
const PREVIEW_BORDER_WIDTH = 2;
const SELECTION_OUTLINE_CLASS_NAME = "absolute bg-blue-600";
const SPILL_OUTLINE_CLASS_NAME = "absolute bg-emerald-500";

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

function getOutlineFrame(
  layout: GridLayoutMetrics,
  bounds: ReturnType<typeof normalizeBounds>,
) {
  const rect = getBoundsLayoutRect(layout, bounds);
  if (!rect) return null;

  return {
    rect,
    sides: {
      top: getBoundsSideLayoutRect(layout, bounds, "top", SELECTION_BORDER_WIDTH),
      right: getBoundsSideLayoutRect(layout, bounds, "right", SELECTION_BORDER_WIDTH),
      bottom: getBoundsSideLayoutRect(layout, bounds, "bottom", SELECTION_BORDER_WIDTH),
      left: getBoundsSideLayoutRect(layout, bounds, "left", SELECTION_BORDER_WIDTH),
    },
  };
}

function isSingleCellSelection(
  selection: ReturnType<typeof useSpreadsheetStore.getState>["selection"],
) {
  if (selection.ranges.length !== 1) return false;
  const bounds = normalizeBounds(selection.ranges[0]);
  return (
    bounds.topLeft.row === selection.activeCell.row &&
    bounds.topLeft.col === selection.activeCell.col &&
    bounds.bottomRight.row === selection.activeCell.row &&
    bounds.bottomRight.col === selection.activeCell.col
  );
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
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const canAutofill = selection.ranges.length === 1;

  if (editingCell) return null;

  const outlineFrames = selection.ranges
    .map((range) => getOutlineFrame(layout, normalizeBounds(range)))
    .filter((frame): frame is NonNullable<typeof frame> => frame !== null);
  const primaryFrame = outlineFrames[outlineFrames.length - 1] ?? null;
  const activeSheet = sheets[activeSheetId];
  const activeCellData = activeSheet?.cells[
    cellKey(selection.activeCell.row, selection.activeCell.col)
  ];
  const spillAnchorCoord = activeCellData?.spill?.kind === "anchor"
    ? selection.activeCell
    : activeCellData?.spill?.kind === "child"
      ? activeCellData.spill.anchor
      : null;
  const spillAnchorCell = spillAnchorCoord
    ? activeSheet?.cells[cellKey(spillAnchorCoord.row, spillAnchorCoord.col)]
    : undefined;
  const spillAnchorData = activeCellData?.spill?.kind === "anchor"
    ? activeCellData
    : spillAnchorCell?.spill?.kind === "anchor"
      ? spillAnchorCell
      : undefined;
  const spillAnchorState = spillAnchorData?.spill?.kind === "anchor"
    ? spillAnchorData.spill
    : null;
  const shouldShowSpillOutline = (
    isSingleCellSelection(selection)
    && spillAnchorCoord !== null
    && spillAnchorState !== null
    && (spillAnchorState.width > 1 || spillAnchorState.height > 1)
  );
  const spillFrame = (
    shouldShowSpillOutline
  )
    ? getOutlineFrame(layout, {
        topLeft: { ...spillAnchorCoord },
        bottomRight: {
          row: spillAnchorCoord.row + spillAnchorState.height - 1,
          col: spillAnchorCoord.col + spillAnchorState.width - 1,
        },
      })
    : null;

  const previewBounds = canAutofill ? preview?.expanded ?? null : null;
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
      {outlineFrames.map((frame, index) => (
        <div
          key={`${frame.rect.left}:${frame.rect.top}:${frame.rect.width}:${frame.rect.height}:${index}`}
          data-testid={index === outlineFrames.length - 1 ? "selection-outline" : undefined}
          data-selection-range-index={index}
          className="absolute pointer-events-none z-[11] overflow-visible"
          style={rectToStyle(frame.rect)}
        >
          {frame.sides.top ? (
            <div
              data-selection-side="top"
              className={SELECTION_OUTLINE_CLASS_NAME}
              style={rectToStyle((() => {
                const snapped = snapThinStrokeRect(frame.sides.top, "horizontal");
                const covered = coverGridSeamStrokeRect(snapped, "horizontal");
                return {
                  left: covered.left - frame.rect.left,
                  top: covered.top - frame.rect.top,
                  width: covered.width,
                  height: covered.height,
                };
              })())}
            />
          ) : null}
          {frame.sides.right ? (
            <div
              data-selection-side="right"
              className={SELECTION_OUTLINE_CLASS_NAME}
              style={rectToStyle((() => {
                const snapped = snapThinStrokeRect(frame.sides.right, "vertical");
                const covered = coverGridSeamStrokeRect(snapped, "vertical");
                return {
                  left: covered.left - frame.rect.left,
                  top: covered.top - frame.rect.top,
                  width: covered.width,
                  height: covered.height,
                };
              })())}
            />
          ) : null}
          {frame.sides.bottom ? (
            <div
              data-selection-side="bottom"
              className={SELECTION_OUTLINE_CLASS_NAME}
              style={rectToStyle((() => {
                const snapped = snapThinStrokeRect(frame.sides.bottom, "horizontal");
                const covered = coverGridSeamStrokeRect(snapped, "horizontal");
                return {
                  left: covered.left - frame.rect.left,
                  top: covered.top - frame.rect.top,
                  width: covered.width,
                  height: covered.height,
                };
              })())}
            />
          ) : null}
          {frame.sides.left ? (
            <div
              data-selection-side="left"
              className={SELECTION_OUTLINE_CLASS_NAME}
              style={rectToStyle((() => {
                const snapped = snapThinStrokeRect(frame.sides.left, "vertical");
                const covered = coverGridSeamStrokeRect(snapped, "vertical");
                return {
                  left: covered.left - frame.rect.left,
                  top: covered.top - frame.rect.top,
                  width: covered.width,
                  height: covered.height,
                };
              })())}
            />
          ) : null}
        </div>
      ))}
      {spillFrame ? (
        <div
          data-testid="spill-outline"
          className="absolute pointer-events-none z-[10] overflow-visible"
          style={rectToStyle(spillFrame.rect)}
        >
          {spillFrame.sides.top ? (
            <div
              data-spill-side="top"
              className={SPILL_OUTLINE_CLASS_NAME}
              style={rectToStyle((() => {
                const snapped = snapThinStrokeRect(spillFrame.sides.top, "horizontal");
                const covered = coverGridSeamStrokeRect(snapped, "horizontal");
                return {
                  left: covered.left - spillFrame.rect.left,
                  top: covered.top - spillFrame.rect.top,
                  width: covered.width,
                  height: covered.height,
                };
              })())}
            />
          ) : null}
          {spillFrame.sides.right ? (
            <div
              data-spill-side="right"
              className={SPILL_OUTLINE_CLASS_NAME}
              style={rectToStyle((() => {
                const snapped = snapThinStrokeRect(spillFrame.sides.right, "vertical");
                const covered = coverGridSeamStrokeRect(snapped, "vertical");
                return {
                  left: covered.left - spillFrame.rect.left,
                  top: covered.top - spillFrame.rect.top,
                  width: covered.width,
                  height: covered.height,
                };
              })())}
            />
          ) : null}
          {spillFrame.sides.bottom ? (
            <div
              data-spill-side="bottom"
              className={SPILL_OUTLINE_CLASS_NAME}
              style={rectToStyle((() => {
                const snapped = snapThinStrokeRect(spillFrame.sides.bottom, "horizontal");
                const covered = coverGridSeamStrokeRect(snapped, "horizontal");
                return {
                  left: covered.left - spillFrame.rect.left,
                  top: covered.top - spillFrame.rect.top,
                  width: covered.width,
                  height: covered.height,
                };
              })())}
            />
          ) : null}
          {spillFrame.sides.left ? (
            <div
              data-spill-side="left"
              className={SPILL_OUTLINE_CLASS_NAME}
              style={rectToStyle((() => {
                const snapped = snapThinStrokeRect(spillFrame.sides.left, "vertical");
                const covered = coverGridSeamStrokeRect(snapped, "vertical");
                return {
                  left: covered.left - spillFrame.rect.left,
                  top: covered.top - spillFrame.rect.top,
                  width: covered.width,
                  height: covered.height,
                };
              })())}
            />
          ) : null}
        </div>
      ) : null}
      {canAutofill && primaryFrame ? (
        <div
          className="absolute z-[12] shadow-sm"
          data-testid="fill-handle"
          style={{
            left: `${primaryFrame.rect.left + primaryFrame.rect.width - HANDLE_SIZE / 2}px`,
            top: `${primaryFrame.rect.top + primaryFrame.rect.height - HANDLE_SIZE / 2}px`,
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
      ) : null}
    </>
  );
}
