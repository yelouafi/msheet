import {isNumericValue} from "@msheet/core/numeric";
import {presentationColor} from "./presentation-color";
import type { RectBounds } from "@msheet/core/bounds";
import type {
  PivotTableCellStyleReadModel,
  WorkbookCheckboxReadModel,
} from "@msheet/session";
import {
  getBoundsLayoutRect,
  gridWindowToBounds,
  type GridLayoutMetrics,
  type GridWindow,
  type LayoutRect,
} from "@msheet/grid-layout";
import type {
  CanvasCell,
  CanvasCheckboxReadModel,
  CanvasCellTextClipRect,
  CanvasCellVerticalAlign,
  CanvasCellWrapStyle,
} from "./sheet-canvas-types";
import {
  type CanvasCellPaintData,
  getCanvasCellFont,
  getCanvasCellIndentLevel,
  getCanvasCellLineHeight,
  getCanvasCellTextDecorations,
  getCanvasCellTextSize,
  getCanvasCellVerticalAlign,
  getCanvasCellWrapStyle,
} from "./sheet-canvas-cell-style";
import { getCanvasTableCellStyle } from "./sheet-canvas-table-style";
import { getCanvasPivotTableCellStyle } from "./sheet-canvas-pivot-table-style";
import type { GridReadCell, GridReadTable } from "./grid-read-types";

export interface CanvasCellModelSource {
  bounds: RectBounds;
  checkbox?: CanvasCheckboxReadModel;
  dataBar?: CanvasCell["dataBar"];
  iconSet?: CanvasCell["iconSet"];
  hasNote?: boolean;
  displayText: string;
  isNumeric?: boolean;
  explicitBackgroundColor: string | null;
  font: string;
  fontSize: number;
  forcedBoldFont: string;
  hiddenFont: string;
  indentLevel?: number;
  isActive: boolean;
  isEditing: boolean;
  isSelected: boolean;
  lineHeight: number;
  pivotTableStyle?: PivotTableCellStyleReadModel;
  rect: CanvasCell["rect"];
  strikethrough: boolean;
  textAlign: CanvasCell["textAlign"];
  textClipRect: CanvasCellTextClipRect;
  textLayoutRect?: LayoutRect;
  centerAcrossRun?: CanvasCellTextClipRect;
  textColorOverride: string | null;
  defaultTextColor?: string;
  underline: boolean;
  verticalAlign: CanvasCellVerticalAlign;
  wrapStyle: CanvasCellWrapStyle;
}

export interface BuildCanvasCellModelsInput {
  includeBounds?: (bounds: RectBounds) => boolean;
  sources: readonly CanvasCellModelSource[];
  tables?: readonly GridReadTable[];
}

export interface CanvasCellSourceProvider<TReadModel extends { bounds: RectBounds }> {
  cacheScope?: object;
  createSource: (model: TReadModel, rect: LayoutRect, window?: GridWindow) => CanvasCellModelSource | null;
  getReadModels: (bounds: RectBounds) => readonly TReadModel[];
  renderKey?: unknown;
}

export interface BuildCanvasCellModelsForWindowInput<TReadModel extends { bounds: RectBounds }>
  extends CanvasCellSourceProvider<TReadModel> {
  includeBounds?: (bounds: RectBounds) => boolean;
  layout: GridLayoutMetrics;
  tables?: readonly GridReadTable[];
  window: GridWindow;
}

export interface CreateCanvasCellModelSourceInput {
  bounds: RectBounds;
  checkbox?: CanvasCheckboxReadModel;
  cell: CanvasCellPaintData | undefined;
  displayText: string;
  isActive: boolean;
  isEditing: boolean;
  isSelected: boolean;
  pivotTableStyle?: PivotTableCellStyleReadModel;
  rect: CanvasCell["rect"];
  scale?: number;
  textAlign: CanvasCell["textAlign"];
  textClipRect: CanvasCellTextClipRect;
  textColorOverride: string | null;
  defaultTextColor?: string;
}

export interface CanvasCellSourceReadModel<TCell = GridReadCell, TCheckbox = WorkbookCheckboxReadModel> {
  defaultTextColor?: string;
  bounds: RectBounds;
  checkbox?: TCheckbox;
  cell: TCell | undefined;
  isActive: boolean;
  isEditing: boolean;
  isSelected: boolean;
  pivotTableStyle?: PivotTableCellStyleReadModel;
}

export interface CanvasCellSourceReader<
  TReadModel extends CanvasCellSourceReadModel<CanvasCellPaintData, CanvasCheckboxReadModel>,
  TReadContext,
> {
  createReadContext: () => TReadContext;
  getCellReadModel: (
    row: number,
    col: number,
    options: { context: TReadContext },
  ) => TReadModel;
  getCellReadModels: (
    bounds: RectBounds,
    options: { context: TReadContext },
  ) => readonly TReadModel[];
}

export interface CanvasCellSourceProviderTextClipInput<
  TReadModel extends CanvasCellSourceReadModel<CanvasCellPaintData, CanvasCheckboxReadModel>,
  TReadContext,
> {
  context: TReadContext;
  model: TReadModel;
  rect: LayoutRect;
  window?: GridWindow;
  resolveCellReadModel: (row: number, col: number) => TReadModel;
}

export interface CreateCanvasCellSourceProviderInput<
  TReadModel extends CanvasCellSourceReadModel<CanvasCellPaintData, CanvasCheckboxReadModel>,
  TReadContext,
> {
  cacheScope?: object;
  layout: GridLayoutMetrics;
  reader: CanvasCellSourceReader<TReadModel, TReadContext>;
  renderKey?: unknown;
  scale?: number;
  resolveDisplayText: (model: TReadModel) => string;
  resolveTextAlign: (model: TReadModel) => CanvasCell["textAlign"];
  resolveTextClipRect: (
    input: CanvasCellSourceProviderTextClipInput<TReadModel, TReadContext>,
  ) => CanvasCellTextClipRect;
  resolveTextColorOverride: (model: TReadModel) => string | null;
}

export function createCanvasCellModelSource({
  bounds,
  checkbox,
  cell,
  displayText,
  isActive,
  isEditing,
  isSelected,
  pivotTableStyle,
  rect,
  scale = 1,
  textAlign,
  textClipRect,
  textColorOverride,
  defaultTextColor,
}: CreateCanvasCellModelSourceInput): CanvasCellModelSource {
  const textDecorations = getCanvasCellTextDecorations(cell);

  return {
    bounds,
    ...(checkbox ? { checkbox } : {}),
    ...(cell?.note ? {hasNote:true} : {}),
    dataBar: cell?.format?.dataBar,
    iconSet: cell?.format?.iconSet,
    displayText,
    isNumeric: isNumericValue(cell?.value),
    explicitBackgroundColor: presentationColor(cell?.format?.bgColor) ?? null,
    font: getCanvasCellFont(cell, false, scale),
    fontSize: getCanvasCellTextSize(cell) * scale,
    forcedBoldFont: getCanvasCellFont(cell, true, scale),
    hiddenFont: getCanvasCellFont(undefined, false, scale),
    indentLevel: getCanvasCellIndentLevel(cell),
    isActive,
    isEditing,
    isSelected,
    lineHeight: getCanvasCellLineHeight(cell) * scale,
    ...(pivotTableStyle ? { pivotTableStyle } : {}),
    rect,
    strikethrough: textDecorations.strikethrough,
    textAlign,
    textClipRect,
    textColorOverride,
    ...(defaultTextColor ? {defaultTextColor} : {}),
    underline: textDecorations.underline,
    verticalAlign: getCanvasCellVerticalAlign(cell),
    wrapStyle: getCanvasCellWrapStyle(cell),
  };
}

export function createCanvasCellSourceProvider<
  TReadModel extends CanvasCellSourceReadModel<CanvasCellPaintData, CanvasCheckboxReadModel>,
  TReadContext,
>({
  cacheScope,
  reader,
  renderKey,
  scale = 1,
  resolveDisplayText,
  resolveTextAlign,
  resolveTextClipRect,
  resolveTextColorOverride,
}: CreateCanvasCellSourceProviderInput<TReadModel, TReadContext>): CanvasCellSourceProvider<TReadModel> {
  const context = reader.createReadContext();
  const resolveCellReadModel = (row: number, col: number) =>
    reader.getCellReadModel(row, col, { context });

  return {
    ...(cacheScope ? { cacheScope } : {}),
    createSource: (model, rect, window) => {
      const displayText = resolveDisplayText(model);
      return createCanvasCellModelSource({
        bounds: model.bounds,
        cell: model.cell,
        displayText,
        isActive: model.isActive,
        isEditing: model.isEditing,
        isSelected: model.isSelected,
        pivotTableStyle: model.pivotTableStyle,
        checkbox: model.checkbox,
        rect,
        scale,
        textAlign: resolveTextAlign(model),
        textClipRect: displayText === ""
          ? { left: rect.left, width: rect.width }
          : resolveTextClipRect({
            context,
            model,
            rect,
            window,
            resolveCellReadModel,
          }),
        textColorOverride: resolveTextColorOverride(model),
        defaultTextColor: model.defaultTextColor,
      });
    },
    getReadModels: (bounds) => reader.getCellReadModels(bounds, { context }),
    ...(renderKey !== undefined ? { renderKey } : {}),
  };
}

export function buildCanvasCellModelsForWindow<TReadModel extends { bounds: RectBounds }>({
  createSource,
  getReadModels,
  includeBounds = () => true,
  layout,
  tables = [],
  window,
}: BuildCanvasCellModelsForWindowInput<TReadModel>): CanvasCell[] {
  const visibleBounds = gridWindowToBounds(window);
  const sources: CanvasCellModelSource[] = [];

  for (const model of getReadModels(visibleBounds)) {
    const { bounds } = model;
    if (!includeBounds(bounds)) continue;
    const rect = getBoundsLayoutRect(layout, bounds);
    if (!rect || rect.width <= 0 || rect.height <= 0) continue;

    const source = createSource(model, rect, window);
    if (source) sources.push(source);
  }

  return buildCanvasCellModels({
    sources,
    tables,
  });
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
  tables: readonly GridReadTable[] = [],
): CanvasCell {
  const tableStyle = getCanvasTableCellStyle(tables, source.bounds.topLeft);
  const pivotTableStyle = getCanvasPivotTableCellStyle(source.pivotTableStyle);
  const structuredStyle = pivotTableStyle ?? tableStyle;
  const hiddenByTable = !!structuredStyle?.hidden;
  const explicitBackgroundColor = hiddenByTable ? null : source.explicitBackgroundColor;
  const selectionBackgroundBlocked = Boolean(
    (structuredStyle && !hiddenByTable) || explicitBackgroundColor,
  );
  const selectionBackgroundColor = selectionBackgroundBlocked
    ? null
    : getCanvasSelectionBackground(source.isActive, source.isSelected);
  const backgroundColor =
    explicitBackgroundColor
    ?? (hiddenByTable ? null : structuredStyle?.backgroundColor)
    ?? null;

  return {
    backgroundColor,
    backgroundPaintLayer: explicitBackgroundColor
      ? "over-grid"
      : "under-grid",
    bounds: source.bounds,
    ...(source.hasNote ? {hasNote:true} : {}),
    ...(source.checkbox && !source.isEditing && !hiddenByTable ? { checkbox: source.checkbox } : {}),
    ...(source.dataBar && !hiddenByTable ? { dataBar: source.dataBar } : {}),
    ...(source.iconSet && !hiddenByTable ? { iconSet: source.iconSet } : {}),
    displayValue: hiddenByTable
      || source.isEditing
      || source.dataBar?.showValue === false
      || source.iconSet?.showValue === false
      ? ""
      : source.displayText,
    isNumeric: source.isNumeric,
    font: hiddenByTable
      ? source.hiddenFont
      : structuredStyle?.bold
        ? source.forcedBoldFont
        : source.font,
    fontSize: source.fontSize,
    ...((source.indentLevel ?? 0) > 0
      ? { indentLevel: source.indentLevel }
      : {}),
    lineHeight: source.lineHeight,
    rect: source.rect,
    ...(selectionBackgroundColor && !source.isActive
      ? { selectionBackgroundColor }
      : {}),
    ...(selectionBackgroundBlocked ? { selectionBackgroundBlocked: true } : {}),
    strikethrough: source.strikethrough,
    textAlign: source.textAlign,
    textClipRect: source.textClipRect,
    ...(source.textLayoutRect ? {textLayoutRect: source.textLayoutRect} : {}),
    ...(source.centerAcrossRun ? {centerAcrossRun: source.centerAcrossRun} : {}),
    textColor: hiddenByTable
      ? "#000"
      : source.textColorOverride ?? structuredStyle?.textColor ?? source.defaultTextColor ?? "#000",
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
