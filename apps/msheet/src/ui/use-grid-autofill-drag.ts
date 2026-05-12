import {
  useCallback,
  useMemo,
  useRef,
  useState,
  type RefObject,
} from "react";
import type { AutofillPlan, CellCoord } from "./spreadsheet-ui-session";
import {
  createGridDragLifecycleSession,
  gridInteractionController,
  type AutofillDragCommitIntent,
  type AutofillDragModel,
  type GridDragLifecycleSession,
  type GridFrameFillPreview,
} from "./spreadsheet-ui-renderer";
import { useGridAutofillStoreBridge } from "./use-grid-autofill-store-bridge";
import type { GridRootWindowDragController } from "./use-grid-root-controller";

type GetCellFromPoint = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface UseGridAutofillDragOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  getCellFromPoint: GetCellFromPoint;
}

export function useGridAutofillDrag({
  gridRef,
  getCellFromPoint,
}: UseGridAutofillDragOptions): {
  fillPreview: GridFrameFillPreview | null;
  startFillDrag: () => boolean;
} & GridRootWindowDragController {
  const dragSession = useMemo<GridDragLifecycleSession<
    AutofillDragModel<AutofillPlan>,
    CellCoord,
    AutofillPlan,
    AutofillDragCommitIntent
  >>(
    () => createGridDragLifecycleSession(),
    [],
  );
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const isFillDraggingRef = useRef(false);
  const autofillStore = useGridAutofillStoreBridge();

  const startFillDrag = useCallback(() => {
    if (!autofillStore.canStartAutofillDrag()) return false;

    const controller = gridInteractionController.createAutofillDrag({
      resolvePreview: autofillStore.getAutofillPlan,
    });
    gridRef.current?.focus();
    setFillPreview(dragSession.start(controller).preview);
    isFillDraggingRef.current = true;
    return true;
  }, [autofillStore, dragSession, gridRef]);

  const onWindowMouseMove = useCallback((event: MouseEvent) => {
    if (!isFillDraggingRef.current) return;

    const coord = getCellFromPoint(event.clientX, event.clientY, true);
    const snapshot = dragSession.update(coord);
    if (snapshot) {
      setFillPreview(snapshot.preview);
    }
  }, [dragSession, getCellFromPoint]);

  const stopFillDrag = useCallback((commit: boolean, event?: MouseEvent) => {
    if (!isFillDraggingRef.current) return;

    const coord = event ? getCellFromPoint(event.clientX, event.clientY, true) : null;
    const result = dragSession.stop({
      commit,
      target: coord,
    });
    if (!result) {
      isFillDraggingRef.current = false;
      setFillPreview(null);
      return;
    }

    if (result.intent) {
      autofillStore.commitAutofill(result.intent.target);
    }

    setFillPreview(result.preview);
    isFillDraggingRef.current = result.active;
  }, [autofillStore, dragSession, getCellFromPoint]);

  const onWindowMouseUp = useCallback((event: MouseEvent) => {
    stopFillDrag(true, event);
  }, [stopFillDrag]);

  const onWindowKeyDown = useCallback((event: KeyboardEvent) => {
    if (!isFillDraggingRef.current || event.key !== "Escape") return;
    stopFillDrag(false);
  }, [stopFillDrag]);

  return {
    fillPreview,
    onWindowKeyDown,
    onWindowMouseMove,
    onWindowMouseUp,
    startFillDrag,
  };
}
