import type { CSSProperties } from "react";
import {
  getBoundsLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import {
  getCellFontFamily,
  getCellFontStyle,
  getCellFontWeight,
  getCellLineHeight,
  getCellTextAlign,
  getCellTextDecorationLine,
  getCellTextSize,
  getCellVerticalAlign,
  getEditorTextInsets,
  getEditorVerticalInsets,
  type CellVerticalAlign,
} from "./cell-text-layout";
import type {
  CellData,
  RectBounds,
} from "./spreadsheet-ui-session";
import type { FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";
import { rectToStyle } from "./layout/sheet-layout";

export interface CellEditorLayoutModel {
  cellHeight: number;
  cellWidth: number;
  editorContainerStyle: CSSProperties;
  editorHeight: number;
  editorTextStyle: CSSProperties;
  editorWidth: number;
  lineHeight: number;
  rect: LayoutRect | null;
  textColor: string;
  verticalAlign: CellVerticalAlign;
}

interface CellEditorLayoutModelInput {
  bounds: RectBounds | null;
  cell: CellData | undefined;
  layout: GridLayoutMetrics;
  measuredContentHeight: number;
  measuredHeight: number | null;
  measuredWidth: number | null;
}

export function getCellEditorLayoutModel({
  bounds,
  cell,
  layout,
  measuredContentHeight,
  measuredHeight,
  measuredWidth,
}: CellEditorLayoutModelInput): CellEditorLayoutModel {
  const rect = bounds ? getBoundsLayoutRect(layout, bounds) : null;
  const cellWidth = rect?.width ?? 0;
  const cellHeight = rect?.height ?? 0;
  const editorWidth = Math.max(cellWidth, measuredWidth ?? cellWidth);
  const editorHeight = Math.max(cellHeight, measuredHeight ?? cellHeight);
  const align = getCellTextAlign(cell);
  const verticalAlign = getCellVerticalAlign(cell);
  const fontSize = getCellTextSize(cell);
  const lineHeight = getCellLineHeight(cell);
  const textInsets = getEditorTextInsets();
  const verticalInsets = getEditorVerticalInsets(cellHeight, measuredContentHeight, verticalAlign);

  return {
    cellHeight,
    cellWidth,
    editorContainerStyle: rect
      ? rectToStyle({
          ...rect,
          width: editorWidth,
          height: editorHeight,
        })
      : {},
    editorHeight,
    editorTextStyle: {
      fontFamily: getCellFontFamily(cell),
      fontSize: `${fontSize}px`,
      fontStyle: getCellFontStyle(cell),
      fontWeight: `${getCellFontWeight(cell)}`,
      textDecorationLine: getCellTextDecorationLine(cell),
      lineHeight: `${lineHeight}px`,
      textAlign: align,
      whiteSpace: "pre",
      paddingLeft: `${textInsets.x}px`,
      paddingRight: `${textInsets.x}px`,
      paddingTop: `${verticalInsets.top}px`,
      paddingBottom: `${verticalInsets.bottom}px`,
    },
    editorWidth,
    lineHeight,
    rect,
    textColor: cell?.format?.textColor ?? "#000",
    verticalAlign,
  };
}

export function isFormulaBarActiveElement(activeElement: Element | null): boolean {
  return (
    typeof HTMLTextAreaElement !== "undefined"
    && activeElement instanceof HTMLTextAreaElement
    && activeElement.getAttribute("aria-label") === "Formula bar"
  );
}

export function getCellEditorMenuVisibility({
  formulaAutocompleteAvailable,
  isEditorFocused,
  isFormulaBarActive,
  keyboardTarget,
}: {
  formulaAutocompleteAvailable: boolean;
  isEditorFocused: boolean;
  isFormulaBarActive: boolean;
  keyboardTarget: string;
}): {
  showAutocompleteMenu: boolean;
  showSignatureHelp: boolean;
} {
  return {
    showAutocompleteMenu: (
      keyboardTarget === "editor"
      && !isFormulaBarActive
      && (isEditorFocused || formulaAutocompleteAvailable)
    ),
    showSignatureHelp: keyboardTarget === "editor" && !isFormulaBarActive,
  };
}

export function getCellEditorPreferredSignaturePlacement(
  autocompletePlacement: FormulaAutocompleteMenuPlacement | null,
): FormulaAutocompleteMenuPlacement | null {
  if (autocompletePlacement === "above") return "below";
  if (autocompletePlacement === "below") return "above";
  return null;
}
