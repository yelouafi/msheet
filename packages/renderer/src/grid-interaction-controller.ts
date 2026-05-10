import {
  createAutofillDragController,
  type AutofillDragController,
  type AutofillDragControllerInput,
} from "./autofill-drag";
import {
  createGridCellPointerDragController,
  type GridCellPointerDragController,
  type GridCellPointerDragControllerInput,
} from "./cell-pointer-drag";
import {
  createGridHeaderSelectionDragController,
  type GridHeaderSelectionDragController,
  type GridHeaderSelectionDragControllerInput,
} from "./header-selection-drag";
import {
  createTableResizeDragController,
  type TableResizeDragController,
  type TableResizeDragControllerInput,
} from "./table-resize-overlay";

export interface GridInteractionController {
  createAutofillDrag: <TPreview>(
    input: AutofillDragControllerInput<TPreview>,
  ) => AutofillDragController<TPreview>;
  createCellPointerDrag: (
    input: GridCellPointerDragControllerInput,
  ) => GridCellPointerDragController;
  createHeaderSelectionDrag: (
    input: GridHeaderSelectionDragControllerInput,
  ) => GridHeaderSelectionDragController;
  createTableResizeDrag: (
    input: TableResizeDragControllerInput,
  ) => TableResizeDragController;
}

export function createGridInteractionController(): GridInteractionController {
  return {
    createAutofillDrag: createAutofillDragController,
    createCellPointerDrag: createGridCellPointerDragController,
    createHeaderSelectionDrag: createGridHeaderSelectionDragController,
    createTableResizeDrag: createTableResizeDragController,
  };
}
