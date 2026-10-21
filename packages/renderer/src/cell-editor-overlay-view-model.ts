import {presentationColor} from "./presentation-color";
import { isNumericValue } from "@msheet/core/numeric";
import type { RectBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
} from "@msheet/core/types";
import {
  getBoundsLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import {
  getCanvasCellFontFamily,
  getCanvasCellFontStyle,
  getCanvasCellFontWeight,
  getCanvasCellLineHeight,
  getCanvasCellTextDecorationLine,
  getCanvasCellTextSize,
  getCanvasCellVerticalAlign,
  type CanvasCellTextDecorationLine,
  type CanvasCellPaintData,
} from "./sheet-canvas-cell-style";
import {
  getSheetOverlayRenderGeometry,
  type GridRenderTransaction,
} from "./transaction";
import type { GridOverlayViewModelBase } from "./grid-overlay-view-model";
import { getSheetOverlayHostLocalRect } from "./sheet-overlay-view-model";

const DISPLAY_FORMAT_PLAIN_TEXT = "@";

export const GRID_CELL_EDITOR_BORDER_WIDTH = 2;
export const GRID_CELL_EDITOR_PADDING_X = 4;
export const GRID_CELL_EDITOR_PADDING_Y = 2;

export type GridCellEditorTextAlign = "left" | "center" | "right";
export type GridCellEditorVerticalAlign = "top" | "middle" | "bottom";
export type GridCellEditorFontStyle = "normal" | "italic";

export interface GridCellEditorTextInsets {
  x: number;
  y: number;
}

export interface GridCellEditorVerticalInsets {
  top: number;
  bottom: number;
}

export interface GridCellEditorTextStyle {
  fontFamily: string;
  fontSize: string;
  fontStyle: GridCellEditorFontStyle;
  fontWeight: string;
  lineHeight: string;
  paddingBottom: string;
  paddingLeft: string;
  paddingRight: string;
  paddingTop: string;
  textAlign: GridCellEditorTextAlign;
  textDecorationLine: CanvasCellTextDecorationLine;
  whiteSpace: "pre";
}

export interface GridCellEditorFormulaRefTextSegment {
  text: string;
  color?: string;
}

export interface GridCellEditorFormulaRef {
  start: number;
  end: number;
  label: string;
  color: string;
  cells: CellCoord[];
  sheet?: string;
}

export interface GridCellEditorFormulaAutocompleteSuggestion {
  key: string;
  kind: "function" | "name" | "table" | "tableColumn" | "structuredReference";
  label: string;
  detail: string;
  insertText?: string;
  continueAutocomplete?: boolean;
}

export interface GridCellEditorFormulaAutocompleteResult {
  query: string;
  replaceStart: number;
  replaceEnd: number;
  suggestions: GridCellEditorFormulaAutocompleteSuggestion[];
}

export interface GridCellEditorFormulaAutocompleteViewModel {
  activeIndex: number;
  result: GridCellEditorFormulaAutocompleteResult | null;
}

export type GridCellEditorFormulaSignatureOptionAnnotation =
  | "ignore_hidden_rows";

export interface GridCellEditorFormulaSignatureOption {
  value: string;
  label: string;
  annotation?: GridCellEditorFormulaSignatureOptionAnnotation;
}

export interface GridCellEditorFormulaSignatureParameter {
  id: string;
  label: string;
  optional: boolean;
  options?: readonly GridCellEditorFormulaSignatureOption[];
}

export interface GridCellEditorFormulaSignature {
  functionId: string;
  displayName: string;
  parameters: readonly GridCellEditorFormulaSignatureParameter[];
  repeatableParameterStart: number | null;
}

export interface GridCellEditorFormulaSignatureHelpResult {
  functionId: string;
  sourceName: string;
  argumentIndex: number;
  argumentStart: number;
  argumentEnd: number;
  activeParameterIndex: number | null;
  signature: GridCellEditorFormulaSignature;
}

export interface GridCellEditorFormulaSignatureHelpViewModel {
  activeOptionIndex: number;
  result: GridCellEditorFormulaSignatureHelpResult | null;
}

export interface GridCellEditorFormulaAssistViewModel {
  argumentSeparator: string;
  autocomplete: GridCellEditorFormulaAutocompleteViewModel;
  refTextSegments: readonly GridCellEditorFormulaRefTextSegment[];
  signatureHelp: GridCellEditorFormulaSignatureHelpViewModel;
}

export interface GridCellEditorOverlaySource {
  defaultTextColor?: string;
  bounds: RectBounds;
  cell: CanvasCellPaintData | undefined;
  editingCell: CellCoord;
  formulaAssist?: GridCellEditorFormulaAssistViewModel;
  sheetId: string;
}

export interface GridCellEditorOverlayViewModel
  extends GridOverlayViewModelBase<"cell-editor"> {
  scale?: number;
  anchorRect: LayoutRect;
  /** Visible pane bounds in the sheet overlay host coordinate system. */
  clipRect?: LayoutRect;
  bounds: RectBounds;
  cellHeight: number;
  cellWidth: number;
  editingCell: CellCoord;
  editorTextStyle: GridCellEditorTextStyle;
  formulaAssist: GridCellEditorFormulaAssistViewModel;
  lineHeight: number;
  rect: LayoutRect;
  sheetId: string;
  textColor: string;
  verticalAlign: GridCellEditorVerticalAlign;
}

export interface CreateGridCellEditorOverlayViewModelInput {
  scale?: number;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source?: GridCellEditorOverlaySource | null;
}

export function createGridCellEditorOverlayViewModel({
  scale: scaleOverride,
  layout,
  renderTransaction,
  source,
}: CreateGridCellEditorOverlayViewModelInput): GridCellEditorOverlayViewModel | null {
  if (!source) return null;

  const anchorRect = getBoundsLayoutRect(layout, source.bounds);
  if (!anchorRect) return null;

  const renderGeometry = getSheetOverlayRenderGeometry(
    renderTransaction,
    anchorRect,
    { anchorRect },
  );
  if (!renderGeometry) return null;

  const rect = getSheetOverlayHostLocalRect(renderTransaction, renderGeometry);
  if (!rect) return null;
  const cellWidth = anchorRect.width;
  const cellHeight = anchorRect.height;
  const scale = scaleOverride ?? Math.max(0.5, renderTransaction.cornerHeaderRect.height / 24);
  if (!Number.isFinite(scale) || scale <= 0) throw new RangeError("Editor scale must be positive and finite.");
  const lineHeight = getCanvasCellLineHeight(source.cell) * scale;
  const verticalAlign = getCanvasCellVerticalAlign(source.cell);

  return {
    anchorRect,
    scale,
    bounds: source.bounds,
    cellHeight,
    cellWidth,
    editingCell: { ...source.editingCell },
    editorTextStyle: createGridCellEditorTextStyle({
      cell: source.cell,
      cellHeight,
      contentHeight: lineHeight,
      scale,
      verticalAlign,
    }),
    formulaAssist: source.formulaAssist ?? createEmptyGridCellEditorFormulaAssist(),
    id: `cell-editor:${source.sheetId}:${source.editingCell.row}:${source.editingCell.col}`,
    kind: "cell-editor",
    lineHeight,
    rect,
    sheetId: source.sheetId,
    textColor: presentationColor(source.cell?.format?.textColor) ?? source.defaultTextColor ?? "#000",
    verticalAlign,
  };
}

export function createGridCellEditorFormulaAssistViewModel({
  argumentSeparator,
  autocompleteIndex,
  getAutocompleteResult,
  getFormulaRefs,
  getRefTextSegments,
  getSignatureHelpResult,
  resolveSignatureOptionIndex,
  signatureOptionIndex,
}: {
  argumentSeparator: string;
  autocompleteIndex: number;
  getAutocompleteResult: () => GridCellEditorFormulaAutocompleteResult | null;
  getFormulaRefs: () => readonly GridCellEditorFormulaRef[];
  getRefTextSegments: (
    refs: readonly GridCellEditorFormulaRef[],
  ) => readonly GridCellEditorFormulaRefTextSegment[];
  getSignatureHelpResult: () => GridCellEditorFormulaSignatureHelpResult | null;
  resolveSignatureOptionIndex: (
    help: GridCellEditorFormulaSignatureHelpResult,
    preferredIndex: number,
  ) => number | null;
  signatureOptionIndex: number;
}): GridCellEditorFormulaAssistViewModel {
  const autocompleteResult = autocompleteIndex >= 0
    ? getAutocompleteResult()
    : null;
  const signatureHelpResult = getSignatureHelpResult();
  const formulaRefs = getFormulaRefs();

  return {
    argumentSeparator,
    autocomplete: {
      activeIndex: autocompleteResult
        ? Math.max(
            0,
            Math.min(autocompleteIndex, autocompleteResult.suggestions.length - 1),
          )
        : 0,
      result: autocompleteResult,
    },
    refTextSegments: formulaRefs.length > 0
      ? getRefTextSegments(formulaRefs)
      : [],
    signatureHelp: {
      activeOptionIndex: signatureHelpResult
        ? resolveSignatureOptionIndex(
            signatureHelpResult,
            signatureOptionIndex,
          ) ?? -1
        : -1,
      result: signatureHelpResult,
    },
  };
}

export function createEmptyGridCellEditorFormulaAssist(): GridCellEditorFormulaAssistViewModel {
  return {
    argumentSeparator: ",",
    autocomplete: {
      activeIndex: 0,
      result: null,
    },
    refTextSegments: [],
    signatureHelp: {
      activeOptionIndex: -1,
      result: null,
    },
  };
}

export function createGridCellEditorTextStyle({
  cell,
  cellHeight,
  contentHeight,
  scale = 1,
  verticalAlign,
}: {
  cell: CanvasCellPaintData | undefined;
  cellHeight: number;
  contentHeight: number;
  scale?: number;
  verticalAlign: GridCellEditorVerticalAlign;
}): GridCellEditorTextStyle {
  const textInsets = getGridCellEditorTextInsets(
    GRID_CELL_EDITOR_BORDER_WIDTH * scale,
    scale,
  );
  const verticalInsets = getGridCellEditorVerticalInsets(
    cellHeight,
    contentHeight,
    verticalAlign,
    GRID_CELL_EDITOR_BORDER_WIDTH * scale,
    scale,
  );

  return {
    fontFamily: getCanvasCellFontFamily(cell),
    fontSize: `${getCanvasCellTextSize(cell) * scale}px`,
    fontStyle: getCanvasCellFontStyle(cell),
    fontWeight: `${getCanvasCellFontWeight(cell)}`,
    lineHeight: `${getCanvasCellLineHeight(cell) * scale}px`,
    paddingBottom: `${verticalInsets.bottom}px`,
    paddingLeft: `${textInsets.x}px`,
    paddingRight: `${textInsets.x}px`,
    paddingTop: `${verticalInsets.top}px`,
    textAlign: getGridCellEditorTextAlign(cell),
    textDecorationLine: getCanvasCellTextDecorationLine(cell),
    whiteSpace: "pre",
  };
}

export function getGridCellEditorTextInsets(
  borderWidth: number = GRID_CELL_EDITOR_BORDER_WIDTH,
  scale: number = 1,
): GridCellEditorTextInsets {
  return {
    x: Math.max(0, (GRID_CELL_EDITOR_PADDING_X * scale) - borderWidth),
    y: Math.max(0, (GRID_CELL_EDITOR_PADDING_Y * scale) - borderWidth),
  };
}

export function getGridCellEditorVerticalInsets(
  cellHeight: number,
  contentHeight: number,
  verticalAlign: GridCellEditorVerticalAlign,
  borderWidth: number = GRID_CELL_EDITOR_BORDER_WIDTH,
  scale: number = 1,
): GridCellEditorVerticalInsets {
  const outerInsets = getGridCellVerticalInsets(
    cellHeight,
    contentHeight,
    verticalAlign,
    scale,
  );
  return {
    top: Math.max(0, outerInsets.top - borderWidth),
    bottom: Math.max(0, outerInsets.bottom - borderWidth),
  };
}

export function getGridCellVerticalInsets(
  cellHeight: number,
  contentHeight: number,
  verticalAlign: GridCellEditorVerticalAlign,
  scale: number = 1,
): GridCellEditorVerticalInsets {
  const paddingY = GRID_CELL_EDITOR_PADDING_Y * scale;
  let top = paddingY;
  if (verticalAlign === "middle") {
    top = Math.max(
      paddingY,
      (cellHeight - contentHeight) / 2,
    );
  } else if (verticalAlign === "bottom") {
    top = Math.max(
      paddingY,
      cellHeight - contentHeight - paddingY,
    );
  }

  return {
    top,
    bottom: Math.max(0, cellHeight - contentHeight - top),
  };
}

export function getGridCellEditorTextAlign(
  cell: CanvasCellPaintData | undefined,
): GridCellEditorTextAlign {
  if (cell?.format?.align) return cell.format.align;
  if (cell?.format?.displayFormat === DISPLAY_FORMAT_PLAIN_TEXT) return "left";
  return isNumericValue(cell?.value) ? "right" : "left";
}
