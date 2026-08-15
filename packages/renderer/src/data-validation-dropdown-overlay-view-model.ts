import type { GridLayoutMetrics, LayoutRect } from "@msheet/grid-layout";
import { getCellLayoutRect } from "@msheet/grid-layout";
import type {
  SpreadsheetDataValidationDropdownReadModel,
  SpreadsheetDataValidationOptionReadModel,
} from "@msheet/session";
import {
  createSheetOverlayButtonModel,
} from "./overlay-commands";
import { getSheetOverlayHostLocalRect } from "./sheet-overlay-view-model";
import type { GridOverlayViewModelBase } from "./grid-overlay-view-model";
import type { GridRenderTransaction } from "./transaction";

const VALIDATION_DROPDOWN_BUTTON_WIDTH = 20;

export interface GridDataValidationDropdownOverlaySource {
  readModel: SpreadsheetDataValidationDropdownReadModel;
}

export interface GridDataValidationDropdownOverlayViewModel
  extends GridOverlayViewModelBase<"data-validation-dropdown"> {
  activeCell: SpreadsheetDataValidationDropdownReadModel["activeCell"];
  buttonRect: LayoutRect;
  inputMessage: SpreadsheetDataValidationDropdownReadModel["inputMessage"];
  options: readonly SpreadsheetDataValidationOptionReadModel[];
  sourceError: SpreadsheetDataValidationDropdownReadModel["sourceError"];
  ruleId: string;
  sheetId: string;
}

export interface CreateGridDataValidationDropdownOverlayViewModelInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source?: GridDataValidationDropdownOverlaySource | null;
}

export function createGridDataValidationDropdownOverlayViewModel({
  layout,
  renderTransaction,
  source,
}: CreateGridDataValidationDropdownOverlayViewModelInput): GridDataValidationDropdownOverlayViewModel | null {
  if (!source) return null;
  const anchorRect = getCellLayoutRect(layout, source.readModel.activeCell);
  if (!anchorRect) return null;
  const buttonModel = createSheetOverlayButtonModel({
    anchorRect,
    buttonHeight: Math.max(18, Math.min(24, anchorRect.height - 2)),
    buttonMinTopInset: 1,
    buttonOutsideOffset: -1,
    buttonWidth: VALIDATION_DROPDOWN_BUTTON_WIDTH,
    renderTransaction,
  });
  if (!buttonModel) return null;
  const buttonRect = getSheetOverlayHostLocalRect(renderTransaction, {
    ...buttonModel,
    rect: buttonModel.buttonRect,
  });
  if (!buttonRect) return null;

  return {
    activeCell: { ...source.readModel.activeCell },
    buttonRect,
    id: `data-validation-dropdown:${source.readModel.sheetId}:${source.readModel.activeCell.row}:${source.readModel.activeCell.col}`,
    inputMessage: source.readModel.inputMessage,
    kind: "data-validation-dropdown",
    options: source.readModel.options,
    sourceError: source.readModel.sourceError,
    ruleId: source.readModel.ruleId,
    sheetId: source.readModel.sheetId,
  };
}
