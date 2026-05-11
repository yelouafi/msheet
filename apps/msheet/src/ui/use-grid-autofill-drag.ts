import {
  useCallback,
  useEffect,
  useMemo,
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
} {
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
  const [isFillDragging, setIsFillDragging] = useState(false);
  const autofillStore = useGridAutofillStoreBridge();

  const startFillDrag = useCallback(() => {
    if (!autofillStore.canStartAutofillDrag()) return false;

    const controller = gridInteractionController.createAutofillDrag({
      resolvePreview: autofillStore.getAutofillPlan,
    });
    gridRef.current?.focus();
    setFillPreview(dragSession.start(controller).preview);
    setIsFillDragging(true);
    return true;
  }, [autofillStore, dragSession, gridRef]);

  useEffect(() => {
    if (!isFillDragging) return;

    const handleWindowMouseMove = (event: MouseEvent) => {
      const coord = getCellFromPoint(event.clientX, event.clientY, true);
      const snapshot = dragSession.update(coord);
      if (snapshot) {
        setFillPreview(snapshot.preview);
      }
    };

    const stopFillDrag = (commit: boolean, event?: MouseEvent) => {
      const coord = event ? getCellFromPoint(event.clientX, event.clientY, true) : null;
      const result = dragSession.stop({
        commit,
        target: coord,
      });
      if (!result) return;

      if (result.intent) {
        autofillStore.commitAutofill(result.intent.target);
      }

      setFillPreview(result.preview);
      setIsFillDragging(result.active);
    };

    const handleWindowMouseUp = (event: MouseEvent) => {
      stopFillDrag(true, event);
    };

    const handleWindowKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        stopFillDrag(false);
      }
    };

    document.addEventListener("mousemove", handleWindowMouseMove);
    document.addEventListener("mouseup", handleWindowMouseUp);
    document.addEventListener("keydown", handleWindowKeyDown);

    return () => {
      document.removeEventListener("mousemove", handleWindowMouseMove);
      document.removeEventListener("mouseup", handleWindowMouseUp);
      document.removeEventListener("keydown", handleWindowKeyDown);
    };
  }, [autofillStore, dragSession, getCellFromPoint, isFillDragging]);

  return {
    fillPreview,
    startFillDrag,
  };
}
