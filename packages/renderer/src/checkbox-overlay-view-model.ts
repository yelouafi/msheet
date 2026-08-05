import type { GridLayoutMetrics, LayoutRect } from "@msheet/grid-layout";
import { getCellLayoutRect } from "@msheet/grid-layout";
import type { SpreadsheetCheckboxReadModel } from "@msheet/session";
import { getSheetOverlayHostLocalRect } from "./sheet-overlay-view-model";
import type { GridOverlayViewModelBase } from "./grid-overlay-view-model";
import type { GridRenderTransaction } from "./transaction";

export interface GridCheckboxOverlaySource {
  readModel: SpreadsheetCheckboxReadModel;
  cellRect?: LayoutRect;
  stickyX: boolean;
  stickyY: boolean;
}

export interface GridCheckboxOverlayViewModel
  extends GridOverlayViewModelBase<"checkbox"> {
  buttonRect: LayoutRect;
  readModel: SpreadsheetCheckboxReadModel;
}

export interface CreateGridCheckboxOverlayViewModelsInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  sources: readonly GridCheckboxOverlaySource[];
}

export function createGridCheckboxOverlayViewModels({
  layout,
  renderTransaction,
  sources,
}: CreateGridCheckboxOverlayViewModelsInput): GridCheckboxOverlayViewModel[] {
  return sources.flatMap((source) => {
    const anchorRect = source.cellRect ?? getCellLayoutRect(layout, source.readModel.coord);
    if (!anchorRect) return [];
    const localRect = getSheetOverlayHostLocalRect(renderTransaction, {
      rect: anchorRect,
      stickyX: source.stickyX,
      stickyY: source.stickyY,
    });
    if (!localRect) return [];
    const size = Math.max(14, Math.min(18, localRect.height - 4));
    return [{
      buttonRect: {
        height: size,
        left: localRect.left + ((localRect.width - size) / 2),
        top: localRect.top + ((localRect.height - size) / 2),
        width: size,
      },
      id: `checkbox:${source.readModel.sheetId}:${source.readModel.coord.row}:${source.readModel.coord.col}:${source.stickyX ? "x" : ""}${source.stickyY ? "y" : ""}`,
      kind: "checkbox" as const,
      readModel: source.readModel,
    }];
  });
}
