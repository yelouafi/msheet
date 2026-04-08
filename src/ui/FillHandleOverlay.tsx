import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "../engine/config";
import { type AutofillPlan } from "../engine/autofill";
import { getSelectionBounds } from "../engine/selection/selection-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { getOffset, getSpanSize } from "./grid-metrics";

const HANDLE_SIZE = 6;

interface FillHandleOverlayProps {
  preview: AutofillPlan | null;
  onHandleMouseDown: (event: React.MouseEvent<HTMLDivElement>) => void;
}

export function FillHandleOverlay({
  preview,
  onHandleMouseDown,
}: FillHandleOverlayProps) {
  const selection = useSpreadsheetStore((s) => s.selection);
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);

  if (editingCell) return null;

  const sheet = sheets[activeSheetId];
  const source = preview?.source ?? getSelectionBounds(selection);
  const sourceLeft = getOffset(sheet.columnWidths, source.topLeft.col, DEFAULT_COL_WIDTH);
  const sourceTop = getOffset(sheet.rowHeights, source.topLeft.row, DEFAULT_ROW_HEIGHT);
  const sourceWidth = getSpanSize(
    sheet.columnWidths,
    source.topLeft.col,
    source.bottomRight.col,
    DEFAULT_COL_WIDTH,
  );
  const sourceHeight = getSpanSize(
    sheet.rowHeights,
    source.topLeft.row,
    source.bottomRight.row,
    DEFAULT_ROW_HEIGHT,
  );

  const previewBounds = preview?.expanded ?? null;
  const previewLeft = previewBounds
    ? getOffset(sheet.columnWidths, previewBounds.topLeft.col, DEFAULT_COL_WIDTH)
    : 0;
  const previewTop = previewBounds
    ? getOffset(sheet.rowHeights, previewBounds.topLeft.row, DEFAULT_ROW_HEIGHT)
    : 0;
  const previewWidth = previewBounds
    ? getSpanSize(
        sheet.columnWidths,
        previewBounds.topLeft.col,
        previewBounds.bottomRight.col,
        DEFAULT_COL_WIDTH,
      )
    : 0;
  const previewHeight = previewBounds
    ? getSpanSize(
        sheet.rowHeights,
        previewBounds.topLeft.row,
        previewBounds.bottomRight.row,
        DEFAULT_ROW_HEIGHT,
      )
    : 0;

  return (
    <>
      {previewBounds ? (
        <div
          className="absolute pointer-events-none z-[8]"
          style={{
            left: `${previewLeft}px`,
            top: `${previewTop}px`,
            width: `${previewWidth}px`,
            height: `${previewHeight}px`,
          }}
        >
          <div
            className="absolute inset-0 border-2 border-dashed"
            style={{
              borderColor: "#1a73e8",
              backgroundColor: "rgba(26, 115, 232, 0.06)",
            }}
          />
        </div>
      ) : null}
      <div
        className="absolute z-[9] shadow-sm"
        data-testid="fill-handle"
        style={{
          left: `${sourceLeft + sourceWidth - HANDLE_SIZE / 2}px`,
          top: `${sourceTop + sourceHeight - HANDLE_SIZE / 2}px`,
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
