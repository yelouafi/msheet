import { useCallback } from "react";
import { focusGrid } from "../store/grid-focus-model";

function isEditableFocusTarget(element: HTMLElement): boolean {
  return Boolean(element.closest("input, textarea, select, [contenteditable='true']"));
}

function focusGridElement(restoreFrom?: HTMLElement | null) {
  const active = document.activeElement;
  if (
    active instanceof HTMLElement
    && active !== restoreFrom
    && isEditableFocusTarget(active)
  ) {
    return;
  }

  const grid = document.querySelector('[data-testid="grid-root"]');
  if (grid instanceof HTMLElement) {
    grid.focus();
  }
}

export function useGridFocusReturn() {
  return useCallback((restoreFrom?: HTMLElement | null) => {
    const source = restoreFrom
      ?? (document.activeElement instanceof HTMLElement ? document.activeElement : null);
    focusGrid();
    requestAnimationFrame(() => focusGridElement(source));
  }, []);
}
