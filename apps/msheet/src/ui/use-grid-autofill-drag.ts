import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type RefObject,
} from "react";
import type { AutofillPlan, CellCoord } from "./spreadsheet-ui-session";
import {
  type AutofillDragController,
  type AutofillDragModel,
  type GridFrameFillPreview,
} from "./spreadsheet-ui-renderer";
import { gridInteractionController } from "./grid-interaction-controller";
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
  const controllerRef = useRef<AutofillDragController<AutofillPlan> | null>(null);
  const dragRef = useRef<AutofillDragModel<AutofillPlan> | null>(null);
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const [isFillDragging, setIsFillDragging] = useState(false);
  const autofillStore = useGridAutofillStoreBridge();

  const updateFillDrag = useCallback((nextDrag: AutofillDragModel<AutofillPlan> | null) => {
    dragRef.current = nextDrag;
    setFillPreview(controllerRef.current?.getPreview(nextDrag) ?? null);
  }, []);

  const startFillDrag = useCallback(() => {
    if (!autofillStore.canStartAutofillDrag()) return false;

    const controller = gridInteractionController.createAutofillDrag({
      resolvePreview: autofillStore.getAutofillPlan,
    });
    controllerRef.current = controller;
    gridRef.current?.focus();
    updateFillDrag(controller.start());
    setIsFillDragging(true);
    return true;
  }, [autofillStore, gridRef, updateFillDrag]);

  useEffect(() => {
    if (!isFillDragging) return;

    const handleWindowMouseMove = (event: MouseEvent) => {
      const controller = controllerRef.current;
      const drag = dragRef.current;
      if (!controller || !drag) return;

      const coord = getCellFromPoint(event.clientX, event.clientY, true);
      updateFillDrag(controller.update({
        model: drag,
        target: coord,
      }));
    };

    const stopFillDrag = (commit: boolean, event?: MouseEvent) => {
      const controller = controllerRef.current;
      const drag = dragRef.current;
      if (!controller || !drag) return;

      const coord = event ? getCellFromPoint(event.clientX, event.clientY, true) : null;
      const result = controller.stop({
        commit,
        model: drag,
        target: coord,
      });
      if (result.intent) {
        autofillStore.commitAutofill(result.intent.target);
      }

      controllerRef.current = null;
      updateFillDrag(result.model);
      setIsFillDragging(false);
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
  }, [autofillStore, getCellFromPoint, isFillDragging, updateFillDrag]);

  return {
    fillPreview,
    startFillDrag,
  };
}
