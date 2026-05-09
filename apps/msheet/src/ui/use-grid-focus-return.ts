import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

function focusGridElement() {
  const grid = document.querySelector('[data-testid="grid-root"]');
  if (grid instanceof HTMLElement) {
    grid.focus();
  }
}

export function useGridFocusReturn() {
  const focusGrid = useSpreadsheetStore((state) => state.focusGrid);

  return useCallback(() => {
    focusGrid();
    requestAnimationFrame(focusGridElement);
  }, [focusGrid]);
}
