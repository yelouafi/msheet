import {
  useCallback,
  useState,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  isGridSurfaceTableSelectionEvent,
  resolveGridSurfaceTableSelectionCursor,
  resolveGridSurfaceTableSelectionPointerDownIntent,
} from "./grid-surface-interaction-intents";
import type { SelectionState } from "./spreadsheet-ui-session";
import type { GridInteractionResolver } from "./use-grid-interaction-resolver";

interface UseGridTableSelectionOptions {
  interactionResolver: GridInteractionResolver;
  selection: SelectionState;
}

export function useGridTableSelection({
  interactionResolver,
  selection,
}: UseGridTableSelectionOptions): {
  tableSelectionCursor: string | null;
  isTableSelectionEvent: (event: ReactMouseEvent<HTMLDivElement>) => boolean;
  onTableSelectionPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => boolean;
  onTableSelectionPointerLeave: () => void;
  onTableSelectionPointerMove: (event: ReactPointerEvent<HTMLDivElement>) => void;
} {
  const [tableSelectionCursor, setTableSelectionCursor] = useState<string | null>(null);

  const isTableSelectionEvent = useCallback((event: ReactMouseEvent<HTMLDivElement>) =>
    isGridSurfaceTableSelectionEvent({
      clientX: event.clientX,
      clientY: event.clientY,
      formulaMode: useSpreadsheetStore.getState().isFormulaMode(),
      interactionResolver,
    }), [interactionResolver]);

  const onTableSelectionPointerMove = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.buttons !== 0) return;
    setTableSelectionCursor(resolveGridSurfaceTableSelectionCursor({
      clientX: event.clientX,
      clientY: event.clientY,
      formulaMode: useSpreadsheetStore.getState().isFormulaMode(),
      interactionResolver,
    }));
  }, [interactionResolver]);

  const onTableSelectionPointerLeave = useCallback(() => {
    setTableSelectionCursor(null);
  }, []);

  const onTableSelectionPointerDown = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (!event.isPrimary) return false;
    if (event.pointerType === "mouse" && event.button !== 0) return false;

    const intent = resolveGridSurfaceTableSelectionPointerDownIntent({
      clientX: event.clientX,
      clientY: event.clientY,
      detail: event.detail,
      formulaMode: useSpreadsheetStore.getState().isFormulaMode(),
      interactionResolver,
      selection,
    });
    if (!intent) return false;

    event.preventDefault();

    const state = useSpreadsheetStore.getState();
    if (state.editingCell) {
      state.commitEdit();
    }

    const nextState = useSpreadsheetStore.getState();
    if (event.metaKey || event.ctrlKey) {
      nextState.addSelectionRange(intent.hit.bounds.topLeft, intent.hit.bounds.bottomRight);
    } else {
      nextState.setSelection(intent.hit.bounds.topLeft, intent.hit.bounds.bottomRight);
    }
    nextState.focusGrid();
    setTableSelectionCursor(intent.cursor);
    return true;
  }, [interactionResolver, selection]);

  return {
    tableSelectionCursor,
    isTableSelectionEvent,
    onTableSelectionPointerDown,
    onTableSelectionPointerLeave,
    onTableSelectionPointerMove,
  };
}
