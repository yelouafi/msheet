import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type RefObject,
} from "react";
import type { AutofillPlan, CellCoord } from "./spreadsheet-ui-session";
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
  const fillPreviewRef = useRef<AutofillPlan | null>(null);
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const [isFillDragging, setIsFillDragging] = useState(false);
  const autofillStore = useGridAutofillStoreBridge();

  const updateFillPreview = useCallback((nextPlan: AutofillPlan | null) => {
    fillPreviewRef.current = nextPlan;
    setFillPreview(nextPlan);
  }, []);

  const startFillDrag = useCallback(() => {
    if (!autofillStore.canStartAutofillDrag()) return false;

    gridRef.current?.focus();
    updateFillPreview(null);
    setIsFillDragging(true);
    return true;
  }, [autofillStore, gridRef, updateFillPreview]);

  useEffect(() => {
    if (!isFillDragging) return;

    const handleWindowMouseMove = (event: MouseEvent) => {
      const coord = getCellFromPoint(event.clientX, event.clientY, true);
      if (!coord) return;
      const plan = autofillStore.getAutofillPlan(coord);
      updateFillPreview(plan);
    };

    const stopFillDrag = (commit: boolean, event?: MouseEvent) => {
      if (commit && event) {
        const coord = getCellFromPoint(event.clientX, event.clientY, true);
        const plan = coord
          ? autofillStore.getAutofillPlan(coord)
          : fillPreviewRef.current;

        if (coord && plan) {
          autofillStore.commitAutofill(coord);
        }
      }

      updateFillPreview(null);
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
  }, [autofillStore, getCellFromPoint, isFillDragging, updateFillPreview]);

  return {
    fillPreview,
    startFillDrag,
  };
}
