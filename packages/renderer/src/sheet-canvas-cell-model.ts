import type { RectBounds } from "@msheet/core/bounds";
import type { SpreadsheetTable } from "@msheet/core/types";
import type {
  CanvasCell,
  CanvasCellTextClipRect,
  CanvasCellVerticalAlign,
  CanvasCellWrapStyle,
} from "./sheet-canvas-types";
import { getCanvasTableCellStyle } from "./sheet-canvas-table-style";

export interface CanvasCellModelSource {
  bounds: RectBounds;
  dataBar?: CanvasCell["dataBar"];
  displayText: string;
  explicitBackgroundColor: string | null;
  font: string;
  fontSize: number;
  forcedBoldFont: string;
  hiddenFont: string;
  isActive: boolean;
  isEditing: boolean;
  isSelected: boolean;
  lineHeight: number;
  rect: CanvasCell["rect"];
  strikethrough: boolean;
  textAlign: CanvasCell["textAlign"];
  textClipRect: CanvasCellTextClipRect;
  textColorOverride: string | null;
  underline: boolean;
  verticalAlign: CanvasCellVerticalAlign;
  wrapStyle: CanvasCellWrapStyle;
}

export interface BuildCanvasCellModelsInput {
  includeBounds?: (bounds: RectBounds) => boolean;
  sources: readonly CanvasCellModelSource[];
  tables?: readonly SpreadsheetTable[];
}

export function buildCanvasCellModels({
  includeBounds = () => true,
  sources,
  tables = [],
}: BuildCanvasCellModelsInput): CanvasCell[] {
  const cells: CanvasCell[] = [];

  for (const source of sources) {
    if (!includeBounds(source.bounds)) continue;
    cells.push(createCanvasCellModel(source, tables));
  }

  return cells;
}

export function createCanvasCellModel(
  source: CanvasCellModelSource,
  tables: readonly SpreadsheetTable[] = [],
): CanvasCell {
  const tableStyle = getCanvasTableCellStyle(tables, source.bounds.topLeft);
  const hiddenByTable = !!tableStyle?.hidden;
  const explicitBackgroundColor = hiddenByTable ? null : source.explicitBackgroundColor;
  const selectionBackgroundColor = tableStyle && !hiddenByTable
    ? null
    : getCanvasSelectionBackground(source.isActive, source.isSelected);
  const backgroundColor =
    explicitBackgroundColor
    ?? (hiddenByTable ? null : tableStyle?.backgroundColor)
    ?? selectionBackgroundColor
    ?? null;

  return {
    backgroundColor,
    backgroundPaintLayer: source.isActive || !!explicitBackgroundColor
      ? "over-grid"
      : "under-grid",
    bounds: source.bounds,
    ...(source.dataBar && !hiddenByTable ? { dataBar: source.dataBar } : {}),
    displayValue: hiddenByTable || source.isEditing || source.dataBar?.showValue === false
      ? ""
      : source.displayText,
    font: hiddenByTable
      ? source.hiddenFont
      : tableStyle?.bold
        ? source.forcedBoldFont
        : source.font,
    fontSize: source.fontSize,
    lineHeight: source.lineHeight,
    rect: source.rect,
    strikethrough: source.strikethrough,
    textAlign: source.textAlign,
    textClipRect: source.textClipRect,
    textColor: hiddenByTable
      ? "#000"
      : source.textColorOverride ?? tableStyle?.textColor ?? "#000",
    underline: source.underline,
    verticalAlign: source.verticalAlign,
    wrapStyle: source.wrapStyle,
  };
}

function getCanvasSelectionBackground(isActive: boolean, isSelected: boolean): string | null {
  if (isActive) return "#fff";
  if (isSelected) return "#e8f0fe";
  return null;
}
