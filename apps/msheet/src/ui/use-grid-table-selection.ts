import {
  useCallback,
  useState,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  getGridClientPoint,
  getGridViewportScrollSnapshot,
} from "./grid-client-point";
import type { GridFrameSourceSnapshot } from "./grid-frame-snapshot";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  hitTestGridInteraction,
  type GridRenderTransaction,
  type TableSelectionHit,
  type TableSelectionHitKind,
} from "./spreadsheet-ui-renderer";
import {
  normalizeBounds,
  type RectBounds,
  type SelectionState,
} from "./spreadsheet-ui-session";

interface UseGridTableSelectionOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSourceSnapshot;
}

const TABLE_COLUMN_SELECTION_CURSOR =
  `url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='18' height='18' viewBox='0 0 18 18'%3E%3Cpath d='M9 14 4 7h10z' fill='%23111111'/%3E%3C/svg%3E") 9 9, default`;
const TABLE_ROW_SELECTION_CURSOR =
  `url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='18' height='18' viewBox='0 0 18 18'%3E%3Cpath d='M14 9 7 4v10z' fill='%23111111'/%3E%3C/svg%3E") 9 9, default`;

function getTableSelectionCursor(kind: TableSelectionHitKind): string {
  if (kind === "column") return TABLE_COLUMN_SELECTION_CURSOR;
  if (kind === "row") return TABLE_ROW_SELECTION_CURSOR;
  return "cell";
}

function areBoundsEqual(left: RectBounds, right: RectBounds): boolean {
  return left.topLeft.row === right.topLeft.row
    && left.topLeft.col === right.topLeft.col
    && left.bottomRight.row === right.bottomRight.row
    && left.bottomRight.col === right.bottomRight.col;
}

function shouldPromoteToFullTableSelection(
  dataHit: TableSelectionHit,
  fullHit: TableSelectionHit | null,
  selection: SelectionState,
): boolean {
  if (!fullHit || dataHit.includeHeaders) return false;
  if (dataHit.kind !== "column" && dataHit.kind !== "table") return false;

  if (selection.ranges.length !== 1) return false;

  return areBoundsEqual(
    normalizeBounds(selection.ranges[0]!),
    normalizeBounds(dataHit.bounds),
  );
}

function getEventTableSelectionHit(
  grid: HTMLDivElement | null,
  layout: GridLayoutMetrics,
  renderTransaction: GridRenderTransaction,
  tableModel: GridFrameSourceSnapshot["tableModel"],
  clientX: number,
  clientY: number,
  clickCount: number,
) {
  if (!grid) return null;

  const state = useSpreadsheetStore.getState();
  if (state.isFormulaMode()) return null;

  const hit = hitTestGridInteraction({
    layout,
    point: getGridClientPoint(grid, clientX, clientY),
    renderTransaction,
    tableSelection: {
      activeSheetId: tableModel.activeSheetId,
      clickCount,
      tables: tableModel.tables,
    },
    viewport: getGridViewportScrollSnapshot(grid),
  });
  return hit?.kind === "table-selection" ? hit.tableSelection : null;
}

export function useGridTableSelection({
  gridRef,
  layout,
  renderTransaction,
  source,
}: UseGridTableSelectionOptions): {
  tableSelectionCursor: string | null;
  isTableSelectionEvent: (event: ReactMouseEvent<HTMLDivElement>) => boolean;
  onTableSelectionPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => boolean;
  onTableSelectionPointerLeave: () => void;
  onTableSelectionPointerMove: (event: ReactPointerEvent<HTMLDivElement>) => void;
} {
  const tableModel = source.tableModel;
  const selection = source.fillModel.selection;
  const [tableSelectionCursor, setTableSelectionCursor] = useState<string | null>(null);

  const getHit = useCallback((
    clientX: number,
    clientY: number,
    clickCount: number,
  ) => getEventTableSelectionHit(
    gridRef.current,
    layout,
    renderTransaction,
    tableModel,
    clientX,
    clientY,
    clickCount,
  ), [gridRef, layout, renderTransaction, tableModel]);

  const isTableSelectionEvent = useCallback((event: ReactMouseEvent<HTMLDivElement>) =>
    Boolean(getHit(event.clientX, event.clientY, 1)), [getHit]);

  const onTableSelectionPointerMove = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.buttons !== 0) return;
    const hit = getHit(event.clientX, event.clientY, 1);
    setTableSelectionCursor(hit ? getTableSelectionCursor(hit.kind) : null);
  }, [getHit]);

  const onTableSelectionPointerLeave = useCallback(() => {
    setTableSelectionCursor(null);
  }, []);

  const onTableSelectionPointerDown = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (!event.isPrimary) return false;
    if (event.pointerType === "mouse" && event.button !== 0) return false;

    const dataHit = getHit(event.clientX, event.clientY, 1);
    if (!dataHit) return false;

    const fullHit = dataHit.kind === "column" || dataHit.kind === "table"
      ? getHit(event.clientX, event.clientY, 2)
      : null;
    const hit = (
      event.detail >= 2
      || shouldPromoteToFullTableSelection(dataHit, fullHit, selection)
    )
      ? fullHit ?? dataHit
      : dataHit;

    event.preventDefault();

    const state = useSpreadsheetStore.getState();
    if (state.editingCell) {
      state.commitEdit();
    }

    const nextState = useSpreadsheetStore.getState();
    if (event.metaKey || event.ctrlKey) {
      nextState.addSelectionRange(hit.bounds.topLeft, hit.bounds.bottomRight);
    } else {
      nextState.setSelection(hit.bounds.topLeft, hit.bounds.bottomRight);
    }
    nextState.focusGrid();
    setTableSelectionCursor(getTableSelectionCursor(hit.kind));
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
