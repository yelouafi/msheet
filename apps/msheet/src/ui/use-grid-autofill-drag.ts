import {
  useEffect,
  useMemo,
  useRef,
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
import type { GridRootWindowDragController } from "./grid-root-interaction-types";

type GetCellFromPoint = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface UseGridAutofillDragOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  getCellFromPoint: GetCellFromPoint;
  setFillPreview: (preview: GridFrameFillPreview | null) => void;
}

interface GridAutofillDragControllerContext {
  autofillStore: ReturnType<typeof useGridAutofillStoreBridge>;
  getCellFromPoint: GetCellFromPoint;
  gridRef: RefObject<HTMLDivElement | null>;
  setFillPreview: (preview: GridFrameFillPreview | null) => void;
}

export function useGridAutofillDrag({
  gridRef,
  getCellFromPoint,
  setFillPreview,
}: UseGridAutofillDragOptions): {
  startFillDrag: () => boolean;
} & GridRootWindowDragController {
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
  useEffect(() => {
    return () => {
      setFillPreview(null);
    };
  }, [setFillPreview]);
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
