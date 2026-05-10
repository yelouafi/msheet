import type {
  CellCoord,
  SelectionState,
  SpreadsheetTable,
} from "@msheet/core/types";
import type {
  GridLayoutMetrics,
  LayoutRect,
} from "@msheet/grid-layout";
import {
  hitTestGridHeader,
  type GridHeaderHit,
} from "./header-hit-testing";
import {
  getGridCellAtPoint,
  getSheetPointFromGridPoint,
  hitTestGridOverlay,
  type GridHitTestPoint,
} from "./grid-hit-testing";
import {
  createBoundsCornerHandleModel,
  type BoundsCornerHandleModel,
} from "./overlay-commands";
import {
  createSelectionOverlayHitModel,
  type SelectionOverlayFrame,
} from "./selection-overlay";
import {
  findActiveTable,
  getTableBounds,
  getTableResizeFrameBounds,
  TABLE_RESIZE_HANDLE_SIZE,
  type TableResizePreview,
} from "./table-resize-overlay";
import {
  getTableSelectionHit,
  type TableSelectionHit,
} from "./table-selection-hit-testing";
import type {
  GridRenderTransaction,
  RenderViewport,
  SheetPoint,
} from "./transaction";

export type GridInteractionHitKind =
  | "header"
  | "table-resize"
  | "fill-handle"
  | "table-selection"
  | "cell";

export type GridInteractionHit =
  | { kind: "header"; header: GridHeaderHit }
  | {
      cursor: "nwse-resize";
      handleBounds: BoundsCornerHandleModel;
      kind: "table-resize";
      table: SpreadsheetTable;
    }
  | {
      cursor: "crosshair";
      fillHandleRect: LayoutRect;
      frame: SelectionOverlayFrame;
      kind: "fill-handle";
    }
  | { kind: "table-selection"; tableSelection: TableSelectionHit }
  | { cell: CellCoord; kind: "cell"; sheetPoint: SheetPoint };

export interface GridInteractionHeaderHitConfig {
  enabled?: boolean;
}

export interface GridInteractionCellHitConfig {
  clampToGrid?: boolean;
  enabled?: boolean;
}

export interface GridInteractionFillHandleHitConfig {
  enabled?: boolean;
  selection: SelectionState;
}

export interface GridInteractionTableResizeHitConfig {
  activeCell: CellCoord;
  activeSheetId: string;
  enabled?: boolean;
  handleSize?: number;
  preview?: TableResizePreview | null;
  tables: readonly SpreadsheetTable[];
}

export interface GridInteractionTableSelectionHitConfig {
  activeSheetId: string;
  clickCount?: number;
  enabled?: boolean;
  tables: readonly SpreadsheetTable[];
}

export interface GridInteractionHitTestInput {
  cell?: boolean | GridInteractionCellHitConfig;
  fillHandle?: false | GridInteractionFillHandleHitConfig;
  header?: boolean | GridInteractionHeaderHitConfig;
  layout: GridLayoutMetrics;
  point: GridHitTestPoint;
  priority?: readonly GridInteractionHitKind[];
  renderTransaction: GridRenderTransaction;
  tableResize?: false | GridInteractionTableResizeHitConfig;
  tableSelection?: false | GridInteractionTableSelectionHitConfig;
  viewport?: Pick<RenderViewport, "scrollLeft" | "scrollTop">;
}

const DEFAULT_INTERACTION_PRIORITY = [
  "header",
  "table-resize",
  "fill-handle",
  "table-selection",
  "cell",
] as const satisfies readonly GridInteractionHitKind[];

export function hitTestGridInteraction(input: GridInteractionHitTestInput): GridInteractionHit | null {
  const priority = input.priority ?? DEFAULT_INTERACTION_PRIORITY;

  for (const kind of priority) {
    const hit = hitTestGridInteractionKind(input, kind);
    if (hit) return hit;
  }

  return null;
}

function hitTestGridInteractionKind(
  input: GridInteractionHitTestInput,
  kind: GridInteractionHitKind,
): GridInteractionHit | null {
  switch (kind) {
    case "header":
      return hitTestInteractionHeader(input);
    case "table-resize":
      return hitTestInteractionTableResize(input);
    case "fill-handle":
      return hitTestInteractionFillHandle(input);
    case "table-selection":
      return hitTestInteractionTableSelection(input);
    case "cell":
      return hitTestInteractionCell(input);
  }
}

function hitTestInteractionHeader({
  header,
  layout,
  point,
  renderTransaction,
  viewport,
}: GridInteractionHitTestInput): GridInteractionHit | null {
  if (!isConfigEnabled(header)) return null;

  const hit = hitTestGridHeader({ layout, point, renderTransaction, viewport });
  return hit ? { kind: "header", header: hit } : null;
}

function hitTestInteractionCell({
  cell,
  layout,
  point,
  renderTransaction,
  viewport,
}: GridInteractionHitTestInput): GridInteractionHit | null {
  if (!isConfigEnabled(cell)) return null;

  const cellHit = getGridCellAtPoint({
    clampToGrid: typeof cell === "object" ? cell.clampToGrid : false,
    layout,
    point,
    renderTransaction,
    viewport,
  });
  if (!cellHit) return null;

  return {
    cell: cellHit,
    kind: "cell",
    sheetPoint: getSheetPointFromGridPoint({ point, renderTransaction, viewport }),
  };
}

function hitTestInteractionFillHandle({
  fillHandle,
  layout,
  point,
  renderTransaction,
}: GridInteractionHitTestInput): GridInteractionHit | null {
  if (!isConfigEnabled(fillHandle)) return null;

  const hitModel = createSelectionOverlayHitModel({
    layout,
    renderTransaction,
    selection: fillHandle.selection,
  });
  if (!hitModel.canAutofill || !hitModel.fillHandleRect || !hitModel.primaryFrame) return null;
  if (!hitTestGridOverlay({
    point,
    renderTransaction,
    target: {
      ...hitModel.primaryFrame,
      rect: hitModel.fillHandleRect,
    },
  })) return null;

  return {
    cursor: "crosshair",
    fillHandleRect: hitModel.fillHandleRect,
    frame: hitModel.primaryFrame,
    kind: "fill-handle",
  };
}

function hitTestInteractionTableResize({
  layout,
  point,
  renderTransaction,
  tableResize,
}: GridInteractionHitTestInput): GridInteractionHit | null {
  if (!isConfigEnabled(tableResize)) return null;

  const activeTable = findActiveTable(
    tableResize.tables,
    tableResize.activeSheetId,
    tableResize.activeCell,
  );
  if (!activeTable) return null;

  const activeBounds = getTableBounds(activeTable);
  const handleBounds = tableResize.preview?.tableId === activeTable.id
    ? tableResize.preview.bounds
    : activeBounds;
  const handleModel = createBoundsCornerHandleModel({
    bounds: getTableResizeFrameBounds(activeTable, handleBounds),
    layout,
    renderTransaction,
    size: tableResize.handleSize ?? TABLE_RESIZE_HANDLE_SIZE,
  });
  if (!handleModel) return null;
  if (!hitTestGridOverlay({
    point,
    renderTransaction,
    target: handleModel,
  })) return null;

  return {
    cursor: "nwse-resize",
    handleBounds: handleModel,
    kind: "table-resize",
    table: activeTable,
  };
}

function hitTestInteractionTableSelection({
  layout,
  point,
  renderTransaction,
  tableSelection,
  viewport,
}: GridInteractionHitTestInput): GridInteractionHit | null {
  if (!isConfigEnabled(tableSelection)) return null;

  const tableSelectionHit = getTableSelectionHit({
    activeSheetId: tableSelection.activeSheetId,
    clickCount: tableSelection.clickCount,
    layout,
    point: getSheetPointFromGridPoint({ point, renderTransaction, viewport }),
    tables: tableSelection.tables,
  });

  return tableSelectionHit
    ? { kind: "table-selection", tableSelection: tableSelectionHit }
    : null;
}

function isConfigEnabled(
  config:
    | boolean
    | { enabled?: boolean }
    | false
    | null
    | undefined,
): config is true | { enabled?: boolean } {
  if (!config) return false;
  if (typeof config === "boolean") return config;
  return config.enabled !== false;
}
