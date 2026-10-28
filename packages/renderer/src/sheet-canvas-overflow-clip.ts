import type { RectBounds } from "@msheet/core/bounds";
import type { GridLayoutMetrics, GridWindow } from "@msheet/grid-layout";
import type {
  CanvasCell,
  CanvasCellTextClipRect,
  CanvasCellWrapStyle,
} from "./sheet-canvas-types";

export interface CanvasOverflowClipCellModel {
  blocksOverflow?: boolean;
  backgroundColor: string | null;
  dataBar?: CanvasCell["dataBar"];
  iconSet?: CanvasCell["iconSet"];
  displayText: string;
  isBlank: boolean;
  isMerged: boolean;
}

export interface CanvasOverflowTextClipRectInput {
  bounds: RectBounds;
  layout: GridLayoutMetrics;
  rect: CanvasCellTextClipRect;
  resolveCell: (row: number, col: number) => CanvasOverflowClipCellModel;
  textAlign: CanvasCell["textAlign"];
  wrapStyle: CanvasCellWrapStyle;
  window?: GridWindow;
}

export interface CanvasOverflowTextClipRectForReaderInput<TReadModel>
  extends Omit<CanvasOverflowTextClipRectInput, "resolveCell"> {
  resolveCellBackgroundColor: (model: TReadModel) => string | null;
  resolveCellDataBar?: (model: TReadModel) => CanvasCell["dataBar"] | undefined;
  resolveCellIconSet?: (model: TReadModel) => CanvasCell["iconSet"] | undefined;
  resolveCellDisplayText: (model: TReadModel) => string;
  resolveCellIsBlank: (model: TReadModel) => boolean;
  resolveCellIsMerged: (model: TReadModel) => boolean;
  resolveCellBlocksOverflow?: (model: TReadModel) => boolean;
  resolveCellReadModel: (row: number, col: number) => TReadModel;
}

export function getCanvasOverflowTextClipRect({
  bounds,
  layout,
  rect,
  resolveCell,
  textAlign,
  wrapStyle,
  window,
}: CanvasOverflowTextClipRectInput): CanvasCellTextClipRect {
  if (wrapStyle !== "overflow") {
    return {
      left: rect.left,
      width: rect.width,
    };
  }

  const totalCols = Math.max(0, layout.columnBoundaries.length - 1);
  // Cover everything paintable in the pane and at least one positive-width
  // neighbor: left expansion also controls right-aligned overflow painting.
  let colEnd = Math.min(totalCols - 1, Math.max(window?.colEnd ?? totalCols - 1, bounds.bottomRight.col + 1));
  let colStart = Math.max(0, Math.min(window?.colStart ?? 0, bounds.topLeft.col - 1));
  let clipLeft = rect.left;
  let clipRight = rect.left + rect.width;

  const isBlocked = (col: number): boolean => {
    if (col < 0 || col >= totalCols) return true;

    const neighbor = resolveCell(bounds.topLeft.row, col);
    if (neighbor.blocksOverflow) return true;
    if (neighbor.isMerged) return true;
    if (neighbor.backgroundColor !== null) return true;
    if (neighbor.dataBar) return true;
    if (neighbor.iconSet) return true;
    if (neighbor.isBlank) return false;
    return neighbor.displayText !== "";
  };

  if (textAlign !== "right") {
    // Equal boundaries mean the bound still only spans zero-width neighbors.
    while (colEnd < totalCols - 1
      && layout.columnBoundaries[colEnd + 1] === layout.columnBoundaries[bounds.bottomRight.col + 1]) colEnd++;
    for (let col = bounds.bottomRight.col + 1; col <= colEnd; col++) {
      if (isBlocked(col)) break;
      clipRight = layout.columnBoundaries[col + 1] ?? clipRight;
    }
  }

  if (textAlign !== "left") {
    while (colStart > 0
      && layout.columnBoundaries[colStart] === layout.columnBoundaries[bounds.topLeft.col]) colStart--;
    for (let col = bounds.topLeft.col - 1; col >= colStart; col--) {
      if (isBlocked(col)) break;
      clipLeft = layout.columnBoundaries[col] ?? clipLeft;
    }
  }

  return {
    left: clipLeft,
    width: Math.max(rect.width, clipRight - clipLeft),
  };
}

export function getCanvasOverflowTextClipRectForReader<TReadModel>({
  resolveCellBackgroundColor,
  resolveCellDataBar,
  resolveCellIconSet,
  resolveCellDisplayText,
  resolveCellIsBlank,
  resolveCellIsMerged,
  resolveCellBlocksOverflow,
  resolveCellReadModel,
  ...input
}: CanvasOverflowTextClipRectForReaderInput<TReadModel>): CanvasCellTextClipRect {
  return getCanvasOverflowTextClipRect({
    ...input,
    resolveCell: (row, col) => {
      const model = resolveCellReadModel(row, col);
      const isBlank = resolveCellIsBlank(model);

      return {
        blocksOverflow: resolveCellBlocksOverflow?.(model),
        backgroundColor: resolveCellBackgroundColor(model),
        dataBar: resolveCellDataBar?.(model),
        iconSet: resolveCellIconSet?.(model),
        displayText: isBlank ? "" : resolveCellDisplayText(model),
        isBlank,
        isMerged: resolveCellIsMerged(model),
      };
    },
  });
}
