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
  isGridSelectionCellSelected,
  isGridSelectionWholeColumn,
  isGridSelectionWholeRow,
  resolveGridBodyContextMenuTarget,
  resolveGridBodyOverlayCursor,
  resolveGridBodyOverlayPointerDownIntent,
  resolveGridHeaderContextMenuIntent,
  resolveGridHeaderCursor,
  resolveGridHeaderDoubleClickIntent,
  resolveGridHeaderMouseDownIntent,
  resolveGridTableSelectionCursor,
  resolveGridTableSelectionPointerDownIntent,
  shouldResolveGridFullTableSelectionHit,
} from "./grid-interaction-intents";
import {
  resolveGridCellHit,
  resolveGridInteractionFrameBodyOverlayHit,
  resolveGridInteractionFrameCellHit,
  resolveGridInteractionFrameColumnHeaderAtPoint,
  resolveGridInteractionFrameHeaderHit,
  resolveGridInteractionFrameRowHeaderAtPoint,
  resolveGridInteractionFrameTableSelectionHit,
} from "./grid-interaction-hit-testing";
import {
  createTableResizeDragController,
  findActiveTable,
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
  findActiveTable: typeof findActiveTable;
  isSelectionCellSelected: typeof isGridSelectionCellSelected;
  isSelectionWholeColumn: typeof isGridSelectionWholeColumn;
  isSelectionWholeRow: typeof isGridSelectionWholeRow;
  resolveBodyContextMenuTarget: typeof resolveGridBodyContextMenuTarget;
  resolveBodyOverlayCursor: typeof resolveGridBodyOverlayCursor;
  resolveBodyOverlayPointerDownIntent: typeof resolveGridBodyOverlayPointerDownIntent;
  resolveCellHit: typeof resolveGridCellHit;
  resolveFrameBodyOverlayHit: typeof resolveGridInteractionFrameBodyOverlayHit;
  resolveFrameCellHit: typeof resolveGridInteractionFrameCellHit;
  resolveFrameColumnHeaderAtPoint: typeof resolveGridInteractionFrameColumnHeaderAtPoint;
  resolveFrameHeaderHit: typeof resolveGridInteractionFrameHeaderHit;
  resolveFrameRowHeaderAtPoint: typeof resolveGridInteractionFrameRowHeaderAtPoint;
  resolveFrameTableSelectionHit: typeof resolveGridInteractionFrameTableSelectionHit;
  resolveHeaderContextMenuIntent: typeof resolveGridHeaderContextMenuIntent;
  resolveHeaderCursor: typeof resolveGridHeaderCursor;
  resolveHeaderDoubleClickIntent: typeof resolveGridHeaderDoubleClickIntent;
  resolveHeaderMouseDownIntent: typeof resolveGridHeaderMouseDownIntent;
  resolveTableSelectionCursor: typeof resolveGridTableSelectionCursor;
  resolveTableSelectionPointerDownIntent: typeof resolveGridTableSelectionPointerDownIntent;
  shouldResolveFullTableSelectionHit: typeof shouldResolveGridFullTableSelectionHit;
}

export function createGridInteractionController(): GridInteractionController {
  return {
    createAutofillDrag: createAutofillDragController,
    createCellPointerDrag: createGridCellPointerDragController,
    createHeaderSelectionDrag: createGridHeaderSelectionDragController,
    createTableResizeDrag: createTableResizeDragController,
    findActiveTable,
    isSelectionCellSelected: isGridSelectionCellSelected,
    isSelectionWholeColumn: isGridSelectionWholeColumn,
    isSelectionWholeRow: isGridSelectionWholeRow,
    resolveBodyContextMenuTarget: resolveGridBodyContextMenuTarget,
    resolveBodyOverlayCursor: resolveGridBodyOverlayCursor,
    resolveBodyOverlayPointerDownIntent: resolveGridBodyOverlayPointerDownIntent,
    resolveCellHit: resolveGridCellHit,
    resolveFrameBodyOverlayHit: resolveGridInteractionFrameBodyOverlayHit,
    resolveFrameCellHit: resolveGridInteractionFrameCellHit,
    resolveFrameColumnHeaderAtPoint: resolveGridInteractionFrameColumnHeaderAtPoint,
    resolveFrameHeaderHit: resolveGridInteractionFrameHeaderHit,
    resolveFrameRowHeaderAtPoint: resolveGridInteractionFrameRowHeaderAtPoint,
    resolveFrameTableSelectionHit: resolveGridInteractionFrameTableSelectionHit,
    resolveHeaderContextMenuIntent: resolveGridHeaderContextMenuIntent,
    resolveHeaderCursor: resolveGridHeaderCursor,
    resolveHeaderDoubleClickIntent: resolveGridHeaderDoubleClickIntent,
    resolveHeaderMouseDownIntent: resolveGridHeaderMouseDownIntent,
    resolveTableSelectionCursor: resolveGridTableSelectionCursor,
    resolveTableSelectionPointerDownIntent: resolveGridTableSelectionPointerDownIntent,
    shouldResolveFullTableSelectionHit: shouldResolveGridFullTableSelectionHit,
  };
}
