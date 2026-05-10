import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type RefObject,
} from "react";
import type { AutofillPlan, CellCoord } from "./spreadsheet-ui-session";
import {
  createAutofillDragModel,
  resolveAutofillDragStop,
  updateAutofillDragModel,
  type AutofillDragModel,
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
  fillPreview: AutofillPlan | null;
  startFillDrag: () => boolean;
} {
  const dragRef = useRef<AutofillDragModel<AutofillPlan> | null>(null);
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const [isFillDragging, setIsFillDragging] = useState(false);
  const autofillStore = useGridAutofillStoreBridge();

  const updateFillDrag = useCallback((nextDrag: AutofillDragModel<AutofillPlan> | null) => {
    dragRef.current = nextDrag;
    setFillPreview(nextDrag?.preview ?? null);
  }, []);

  const startFillDrag = useCallback(() => {
    if (!autofillStore.canStartAutofillDrag()) return false;

    const drag = createAutofillDragModel<AutofillPlan>();
    gridRef.current?.focus();
    updateFillDrag(drag);
    setIsFillDragging(true);
    return true;
  }, [autofillStore, gridRef, updateFillDrag]);

  useEffect(() => {
    if (!isFillDragging) return;

    const handleWindowMouseMove = (event: MouseEvent) => {
      const drag = dragRef.current;
      if (!drag) return;

      const coord = getCellFromPoint(event.clientX, event.clientY, true);
      updateFillDrag(updateAutofillDragModel({
        model: drag,
        resolvePreview: autofillStore.getAutofillPlan,
        target: coord,
      }));
    };

    const stopFillDrag = (commit: boolean, event?: MouseEvent) => {
      const drag = dragRef.current;
      if (!drag) return;

      const coord = event ? getCellFromPoint(event.clientX, event.clientY, true) : null;
      const result = resolveAutofillDragStop({
        commit,
        model: drag,
        resolvePreview: autofillStore.getAutofillPlan,
        target: coord,
      });
      if (result.intent) {
        autofillStore.commitAutofill(result.intent.target);
      }

      updateFillDrag(null);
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
