import {
  useMemo,
  useState,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  createGridSurfaceTableSelectionController,
  type GridSurfaceTableSelectionController,
} from "./spreadsheet-ui-renderer";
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
  isTableSelectionEvent: (event: ReactMouseEvent<HTMLElement>) => boolean;
  onTableSelectionPointerDown: (event: ReactPointerEvent<HTMLElement>) => boolean;
  onTableSelectionPointerLeave: () => void;
  onTableSelectionPointerMove: (event: ReactPointerEvent<HTMLElement>) => void;
} {
  const [tableSelectionCursor, setTableSelectionCursor] = useState<string | null>(null);
  const tableSelectionController = useMemo<GridSurfaceTableSelectionController<
    ReactPointerEvent<HTMLElement>,
    ReactMouseEvent<HTMLElement>
  >>(
    () => createGridSurfaceTableSelectionController({
      actions: {
        selectTableRange: (intent, additive) => {
          const state = useSpreadsheetStore.getState();
          if (state.editingCell) {
            state.commitEdit();
          }

          const nextState = useSpreadsheetStore.getState();
          if (additive) {
            nextState.addSelectionRange(intent.hit.bounds.topLeft, intent.hit.bounds.bottomRight);
          } else {
            nextState.setSelection(intent.hit.bounds.topLeft, intent.hit.bounds.bottomRight);
          }
          nextState.focusGrid();
        },
        setCursor: setTableSelectionCursor,
      },
      getFormulaMode: () => useSpreadsheetStore.getState().isFormulaMode(),
      getInteractionResolver: () => interactionResolver,
      getSelection: () => selection,
    }),
    [
      interactionResolver,
      selection,
    ],
  );

  return {
    tableSelectionCursor,
    isTableSelectionEvent: tableSelectionController.isTableSelectionEvent,
    onTableSelectionPointerDown: tableSelectionController.onPointerDown,
    onTableSelectionPointerLeave: tableSelectionController.onPointerLeave,
    onTableSelectionPointerMove: tableSelectionController.onPointerMove,
  };
}
