import { memo } from "react";
import {
  EMPTY_CELL_DISPLAY,
  formatCellDisplay,
  getCellDisplayTextColor,
  type CellData,
} from "./spreadsheet-ui-session";
import {
  getCellOverflowWrap,
  getCellFontFamily,
  getCellLineHeight,
  getCellTextSize,
  getCellTextDecorationLine,
  CELL_PADDING_Y,
  getCellTextAlign,
  getCellVerticalAlign,
  getCellWhiteSpace,
  getCellWrapStyle,
} from "./cell-text-layout";
import { getCellBackgroundColor } from "./overflow-clip";
import { useCellRendererStoreBridge } from "./use-cell-renderer-store-bridge";

interface CellRendererProps {
  row: number;
  col: number;
}

function getAlign(cell: CellData | undefined): string {
  return getCellTextAlign(cell);
}

function getJustifyContent(
  align: string,
): "flex-start" | "center" | "flex-end" {
  if (align === "center") return "center";
  if (align === "right") return "flex-end";
  return "flex-start";
}

function getAlignItems(
  verticalAlign: "top" | "middle" | "bottom",
): "flex-start" | "center" | "flex-end" {
  if (verticalAlign === "top") return "flex-start";
  if (verticalAlign === "bottom") return "flex-end";
  return "center";
}

export const CellRenderer = memo(function CellRenderer({ row, col }: CellRendererProps) {
  const {
    cell,
    displaySettings,
    isActive,
    isEditing,
    isSelected,
  } = useCellRendererStoreBridge(row, col);

  const display = isEditing
    ? EMPTY_CELL_DISPLAY
    : formatCellDisplay(
      cell,
      displaySettings.locale,
      displaySettings.dateOrderPreference,
      displaySettings.decimalSeparator,
      displaySettings.thousandsSeparator,
      displaySettings.functionLanguage,
    );
  const align = getAlign(cell);
  const verticalAlign = getCellVerticalAlign(cell);
  const wrapStyle = getCellWrapStyle(cell);
  const fontSize = getCellTextSize(cell);
  const lineHeight = getCellLineHeight(cell);
  const dataBar = cell?.format?.dataBar;
  const displayText = dataBar?.showValue === false ? "" : display.text;
  const dataBarSideRatio = dataBar
    ? dataBar.direction === "negative"
      ? dataBar.axisRatio
      : 1 - dataBar.axisRatio
    : 0;
  const dataBarWidthRatio = dataBar ? dataBarSideRatio * dataBar.ratio : 0;
  const dataBarLeftRatio = dataBar
    ? dataBar.direction === "negative"
      ? dataBar.axisRatio - dataBarWidthRatio
      : dataBar.axisRatio
    : 0;

  return (
    <div
      className={`relative flex h-full w-full px-1 select-none ${wrapStyle === "overflow" ? "overflow-visible" : "overflow-hidden"}`}
      style={{
        justifyContent: getJustifyContent(align),
        alignItems: getAlignItems(verticalAlign),
        fontFamily: getCellFontFamily(cell),
        fontSize: `${fontSize}px`,
        fontWeight: cell?.format?.bold ? "bold" : "normal",
        fontStyle: cell?.format?.italic ? "italic" : "normal",
        textDecorationLine: getCellTextDecorationLine(cell),
        color: getCellDisplayTextColor(cell, display),
        backgroundColor: getCellBackgroundColor(cell, isActive, isSelected) ?? "white",
        paddingTop: `${CELL_PADDING_Y}px`,
        paddingBottom: `${CELL_PADDING_Y}px`,
      }}
    >
      {dataBar ? (
        <div aria-hidden="true" className="pointer-events-none absolute inset-x-[2px] top-[3px] z-0 h-[calc(100%-6px)]">
          {dataBarWidthRatio > 0 ? (
            <div
              className="absolute top-0 h-full"
              style={{
                left: `${dataBarLeftRatio * 100}%`,
                width: `${dataBarWidthRatio * 100}%`,
                backgroundColor: dataBar.color,
              }}
            />
          ) : null}
          {dataBar.axisRatio > 0 && dataBar.axisRatio < 1 ? (
            <div
              className="absolute top-0 h-full w-px"
              style={{
                left: `${dataBar.axisRatio * 100}%`,
                backgroundColor: dataBar.axisColor,
              }}
            />
          ) : null}
        </div>
      ) : null}
      <div
        className="relative z-[1]"
        style={{
          width: wrapStyle === "wrap" ? "100%" : "max-content",
          lineHeight: `${lineHeight}px`,
          textAlign: align as "left" | "center" | "right",
          whiteSpace: getCellWhiteSpace(wrapStyle),
          overflowWrap: getCellOverflowWrap(wrapStyle),
        }}
      >
        {displayText}
      </div>
    </div>
  );
});
