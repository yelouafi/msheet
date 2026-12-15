import type { RectBounds } from "@msheet/core/bounds";
import type { GridLayoutMetrics, GridWindow } from "@msheet/grid-layout";
import type {
  CanvasCell,
  CanvasCellTextClipRect,
  CanvasCellWrapStyle,
} from "./sheet-canvas-types";

import {getSheetTextOverflowClipRect} from "./sheet-text-overflow-clip";

export interface CanvasOverflowClipCellModel {
  hasCheckbox?: boolean;
  isRunFollower?: boolean;
  hidden?: boolean;
  dataBar?: CanvasCell["dataBar"];
  iconSet?: CanvasCell["iconSet"];
  hasContent: boolean;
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
  resolveCellDataBar?: (model: TReadModel) => CanvasCell["dataBar"] | undefined;
  resolveCellIconSet?: (model: TReadModel) => CanvasCell["iconSet"] | undefined;
  resolveCellHasContent: (model: TReadModel) => boolean;
  resolveCellIsRunFollower?: (model: TReadModel) => boolean;
  resolveCellHidden?: (model: TReadModel) => boolean;
  resolveCellIsMerged: (model: TReadModel) => boolean;
  resolveCellHasCheckbox?: (model: TReadModel) => boolean;
  resolveCellReadModel: (row: number, col: number) => TReadModel;
}

export function getCanvasOverflowTextClipRect({layout, window, ...input}: CanvasOverflowTextClipRectInput): CanvasCellTextClipRect {
  return getSheetTextOverflowClipRect({...input, columnBoundaries: layout.columnBoundaries,
    scanColumns: window ? {start: window.colStart, end: window.colEnd} : undefined});
}

export function getCanvasOverflowTextClipRectForReader<TReadModel>({
  resolveCellDataBar,
  resolveCellIconSet,
  resolveCellHasContent,
  resolveCellHidden,
  resolveCellIsRunFollower,
  resolveCellIsMerged,
  resolveCellHasCheckbox,
  resolveCellReadModel,
  ...input
}: CanvasOverflowTextClipRectForReaderInput<TReadModel>): CanvasCellTextClipRect {
  return getCanvasOverflowTextClipRect({
    ...input,
    resolveCell: (row, col) => {
      const model = resolveCellReadModel(row, col);

      return {
        hasCheckbox: resolveCellHasCheckbox?.(model),
        hidden: resolveCellHidden?.(model),
        isRunFollower: resolveCellIsRunFollower?.(model),
        dataBar: resolveCellDataBar?.(model),
        iconSet: resolveCellIconSet?.(model),
        hasContent: resolveCellHasContent(model),
        isMerged: resolveCellIsMerged(model),
      };
    },
  });
}
