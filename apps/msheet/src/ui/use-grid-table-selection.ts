import {
  useCallback,
  useState,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { GridFrameSourceSnapshot } from "./grid-frame-snapshot";
import {
  createGridInteractionController,
} from "./spreadsheet-ui-renderer";
import type { GridInteractionResolver } from "./use-grid-interaction-resolver";

const gridInteractionController = createGridInteractionController();

interface UseGridTableSelectionOptions {
  interactionResolver: GridInteractionResolver;
  source: GridFrameSourceSnapshot;
}

export function useGridTableSelection({
  interactionResolver,
  source,
}: UseGridTableSelectionOptions): {
  tableSelectionCursor: string | null;
  isTableSelectionEvent: (event: ReactMouseEvent<HTMLDivElement>) => boolean;
  onTableSelectionPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => boolean;
  onTableSelectionPointerLeave: () => void;
  onTableSelectionPointerMove: (event: ReactPointerEvent<HTMLDivElement>) => void;
} {
  const selection = source.fillModel.selection;
  const [tableSelectionCursor, setTableSelectionCursor] = useState<string | null>(null);

  const getHit = useCallback((
    clientX: number,
    clientY: number,
    clickCount: number,
  ) => (
    useSpreadsheetStore.getState().isFormulaMode()
      ? null
      : interactionResolver.getTableSelectionHit(clientX, clientY, clickCount)
  ), [interactionResolver]);

  const isTableSelectionEvent = useCallback((event: ReactMouseEvent<HTMLDivElement>) =>
    Boolean(getHit(event.clientX, event.clientY, 1)), [getHit]);

  const onTableSelectionPointerMove = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.buttons !== 0) return;
    const hit = getHit(event.clientX, event.clientY, 1);
    setTableSelectionCursor(gridInteractionController.resolveTableSelectionCursor(hit));
  }, [getHit]);

  const onTableSelectionPointerLeave = useCallback(() => {
    setTableSelectionCursor(null);
  }, []);

  const onTableSelectionPointerDown = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (!event.isPrimary) return false;
    if (event.pointerType === "mouse" && event.button !== 0) return false;

    const dataHit = getHit(event.clientX, event.clientY, 1);
    if (!dataHit) return false;

    const fullHit = gridInteractionController.shouldResolveFullTableSelectionHit(dataHit)
      ? getHit(event.clientX, event.clientY, 2)
      : null;
    const intent = gridInteractionController.resolveTableSelectionPointerDownIntent({
      dataHit,
      detail: event.detail,
      fullHit,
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
  }, [getHit, selection]);

  return {
    tableSelectionCursor,
    isTableSelectionEvent,
    onTableSelectionPointerDown,
    onTableSelectionPointerLeave,
    onTableSelectionPointerMove,
  };
}
