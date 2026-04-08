import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "../engine/config";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

function getOffset(
  sizes: Record<number, number>,
  count: number,
  fallback: number,
): number {
  let total = 0;
  for (let i = 0; i < count; i++) {
    total += sizes[i] ?? fallback;
  }
  return total;
}

function getSpanSize(
  sizes: Record<number, number>,
  start: number,
  end: number,
  fallback: number,
): number {
  let total = 0;
  for (let i = start; i <= end; i++) {
    total += sizes[i] ?? fallback;
  }
  return total;
}

export function ClipboardOverlay() {
  const clipboard = useSpreadsheetStore((s) => s.clipboard);
  const clipboardMode = useSpreadsheetStore((s) => s.clipboardMode);
  const showClipboardOverlay = useSpreadsheetStore((s) => s.showClipboardOverlay);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const sheets = useSpreadsheetStore((s) => s.sheets);

  if (!clipboard || !clipboardMode || !showClipboardOverlay) return null;
  if (clipboard.sourceSheetId !== activeSheetId) return null;

  const sheet = sheets[activeSheetId];
  const { topLeft, bottomRight } = clipboard.bounds;
  const left = getOffset(sheet.columnWidths, topLeft.col, DEFAULT_COL_WIDTH);
  const top = getOffset(sheet.rowHeights, topLeft.row, DEFAULT_ROW_HEIGHT);
  const width = getSpanSize(
    sheet.columnWidths,
    topLeft.col,
    bottomRight.col,
    DEFAULT_COL_WIDTH,
  );
  const height = getSpanSize(
    sheet.rowHeights,
    topLeft.row,
    bottomRight.row,
    DEFAULT_ROW_HEIGHT,
  );

  const primary = clipboardMode === "cut" ? "#d97706" : "#111827";
  const secondary = "#ffffff";
  const fill = clipboardMode === "cut" ? "rgba(245, 158, 11, 0.12)" : "rgba(26, 115, 232, 0.04)";
  const label = clipboardMode === "cut" ? "CUT" : "COPY";

  return (
    <div
      className="absolute pointer-events-none z-[7]"
      style={{
        left: `${left}px`,
        top: `${top}px`,
        width: `${width}px`,
        height: `${height}px`,
      }}
    >
      <div
        className="msheet-clipboard-ants absolute inset-0"
        style={{
          backgroundColor: fill,
          backgroundImage: [
            `repeating-linear-gradient(90deg, ${primary} 0 8px, ${secondary} 8px 14px)`,
            `repeating-linear-gradient(180deg, ${primary} 0 8px, ${secondary} 8px 14px)`,
            `repeating-linear-gradient(90deg, ${primary} 0 8px, ${secondary} 8px 14px)`,
            `repeating-linear-gradient(180deg, ${primary} 0 8px, ${secondary} 8px 14px)`,
          ].join(", "),
          backgroundSize: "100% 2px, 2px 100%, 100% 2px, 2px 100%",
          backgroundPosition: "0 0, 100% 0, 0 100%, 0 0",
          backgroundRepeat: "no-repeat",
          boxShadow:
            clipboardMode === "cut"
              ? "inset 0 0 0 1px rgba(217, 119, 6, 0.45)"
              : "inset 0 0 0 1px rgba(17, 24, 39, 0.2)",
        }}
      />
      <div
        className="absolute -top-5 left-0 rounded-sm px-1.5 py-0.5 text-[10px] font-semibold tracking-[0.16em] text-white shadow-sm"
        style={{
          backgroundColor: clipboardMode === "cut" ? "#d97706" : "#111827",
        }}
      >
        {label}
      </div>
    </div>
  );
}
