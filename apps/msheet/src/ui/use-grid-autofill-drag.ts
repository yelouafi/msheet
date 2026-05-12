import {
  useMemo,
  useRef,
  useState,
  type RefObject,
} from "react";
import type { AutofillPlan, CellCoord } from "./spreadsheet-ui-session";
import {
  createGridAutofillDragController,
  type GridAutofillDragActions,
  type GridAutofillDragController,
  type GridFrameFillPreview,
} from "./spreadsheet-ui-renderer";
import { useGridAutofillStoreBridge } from "./use-grid-autofill-store-bridge";
import type { GridRootWindowDragController } from "./use-grid-root-interaction-system";

type GetCellFromPoint = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface UseGridAutofillDragOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  getCellFromPoint: GetCellFromPoint;
}

interface GridAutofillDragControllerContext {
  autofillStore: ReturnType<typeof useGridAutofillStoreBridge>;
  getCellFromPoint: GetCellFromPoint;
  gridRef: RefObject<HTMLDivElement | null>;
  setFillPreview: (preview: AutofillPlan | null) => void;
}

export function useGridAutofillDrag({
  gridRef,
  getCellFromPoint,
}: UseGridAutofillDragOptions): {
  fillPreview: GridFrameFillPreview | null;
  startFillDrag: () => boolean;
} & GridRootWindowDragController {
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const autofillStore = useGridAutofillStoreBridge();
  const controllerContextRef = useRef<GridAutofillDragControllerContext>({
    autofillStore,
    getCellFromPoint,
    gridRef,
    setFillPreview,
  });
  controllerContextRef.current = {
    autofillStore,
    getCellFromPoint,
    gridRef,
    setFillPreview,
  };
  const autofillController = useMemo<GridAutofillDragController<
    MouseEvent,
    KeyboardEvent
  >>(
    () => createGridAutofillDragController({
      getActions: () => createGridAutofillDragActions(controllerContextRef.current),
      getCellFromPoint: () => controllerContextRef.current.getCellFromPoint,
    }),
    [],
  );

  return {
    fillPreview,
    onWindowKeyDown: autofillController.onWindowKeyDown,
    onWindowMouseMove: autofillController.onWindowMouseMove,
    onWindowMouseUp: autofillController.onWindowMouseUp,
    startFillDrag: autofillController.startFillDrag,
  };
}

function createGridAutofillDragActions({
  autofillStore,
  gridRef,
  setFillPreview,
}: GridAutofillDragControllerContext): GridAutofillDragActions<AutofillPlan> {
  return {
    canStartAutofillDrag: autofillStore.canStartAutofillDrag,
    commitAutofill: autofillStore.commitAutofill,
    focusGrid: () => {
      gridRef.current?.focus();
    },
    resolvePreview: autofillStore.getAutofillPlan,
    setFillPreview,
  };
}
