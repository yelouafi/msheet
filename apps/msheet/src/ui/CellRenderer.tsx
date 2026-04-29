import { memo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  useCellData,
  useIsActiveCell,
  useIsSelected,
} from "../store/selectors";
import type { CellData } from "@msheet/engine/core/types";
import { isError } from "@msheet/engine/core/errors";
import { EMPTY_CELL_DISPLAY, formatCellDisplay } from "./cell-display";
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
  const cell = useCellData(row, col);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
  const isActive = useIsActiveCell(row, col);
  const isSelected = useIsSelected(row, col);
  const isEditing = useSpreadsheetStore((s) =>
    s.editingCell !== null && s.editingCell.row === row && s.editingCell.col === col,
  );

  const display = isEditing
    ? EMPTY_CELL_DISPLAY
    : formatCellDisplay(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    );
  const align = getAlign(cell);
  const verticalAlign = getCellVerticalAlign(cell);
  const wrapStyle = getCellWrapStyle(cell);
  const fontSize = getCellTextSize(cell);
  const lineHeight = getCellLineHeight(cell);
  const hasError = cell?.value && isError(cell.value);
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
        color: hasError ? "#cc0000" : (display.color ?? cell?.format?.textColor ?? "inherit"),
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
