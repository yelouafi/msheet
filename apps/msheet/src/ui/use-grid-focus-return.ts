import { useCallback } from "react";
import { focusGrid } from "../store/grid-interaction-model";

function focusGridElement() {
  const grid = document.querySelector('[data-testid="grid-root"]');
  if (grid instanceof HTMLElement) {
    grid.focus();
  }
}

export function useGridFocusReturn() {
  return useCallback(() => {
    focusGrid();
    requestAnimationFrame(focusGridElement);
  }, []);
}
