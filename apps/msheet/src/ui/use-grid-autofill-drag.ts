import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import { getGridAutofillPlan } from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { AutofillPlan, CellCoord } from "./spreadsheet-ui-session";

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
  onFillHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
} {
  const fillPreviewRef = useRef<AutofillPlan | null>(null);
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const [isFillDragging, setIsFillDragging] = useState(false);

  const updateFillPreview = useCallback((nextPlan: AutofillPlan | null) => {
    fillPreviewRef.current = nextPlan;
    setFillPreview(nextPlan);
  }, []);

  const onFillHandleMouseDown = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;

    event.preventDefault();
    event.stopPropagation();

    const state = useSpreadsheetStore.getState();
    if (state.editingCell || state.isFormulaMode()) return;

    gridRef.current?.focus();
    updateFillPreview(null);
    setIsFillDragging(true);
  }, [gridRef, updateFillPreview]);

  useEffect(() => {
    if (!isFillDragging) return;

    const handleWindowMouseMove = (event: MouseEvent) => {
      const coord = getCellFromPoint(event.clientX, event.clientY, true);
      if (!coord) return;
      const plan = getGridAutofillPlan(coord);
      updateFillPreview(plan);
    };

    const stopFillDrag = (commit: boolean, event?: MouseEvent) => {
      if (commit && event) {
        const coord = getCellFromPoint(event.clientX, event.clientY, true);
        const plan = coord
          ? getGridAutofillPlan(coord)
          : fillPreviewRef.current;

        if (coord && plan) {
          useSpreadsheetStore.getState().autofillSelectionTo(coord);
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
  }, [getCellFromPoint, isFillDragging, updateFillPreview]);

  return {
    fillPreview,
    onFillHandleMouseDown,
  };
}
