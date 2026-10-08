import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import type {
  GridLayoutMetrics,
  LayoutRect,
} from "@msheet/grid-layout";
import {
  getGridHeaderColumnAtPoint,
  getGridHeaderRowAtPoint,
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
import type {
  GridFrameFillModel,
  GridFrameTableModel,
} from "./grid-frame-model";
import type {
  GridFrameSnapshotOverlays,
  GridFrameSnapshotTables,
} from "./grid-frame-snapshot";
import type { GridReadTable } from "./grid-read-types";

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
      table: GridReadTable;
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
  tables: readonly GridReadTable[];
}

export interface GridInteractionTableSelectionHitConfig {
  activeSheetId: string;
  clickCount?: number;
  enabled?: boolean;
  tables: readonly GridReadTable[];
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

export type GridInteractionBodyOverlayHit = Extract<
  GridInteractionHit,
  { kind: "fill-handle" | "table-resize" }
>;

export type GridInteractionFillModel = Pick<
  GridFrameFillModel,
  "editingCell" | "selection"
>;

export type GridInteractionTableModel = GridFrameTableModel;

export interface GridInteractionResolverPointInput {
  layout: GridLayoutMetrics;
  point: GridHitTestPoint;
  renderTransaction: GridRenderTransaction;
  viewport?: Pick<RenderViewport, "scrollLeft" | "scrollTop">;
}

export interface ResolveGridCellHitInput extends GridInteractionResolverPointInput {
  clampToGrid?: boolean;
}

export interface ResolveGridBodyOverlayHitInput extends GridInteractionResolverPointInput {
  fillModel: GridInteractionFillModel;
  tableModel: GridInteractionTableModel;
  tableResizePreview?: TableResizePreview | null;
}

export interface ResolveGridTableSelectionHitInput extends GridInteractionResolverPointInput {
  clickCount?: number;
  tableModel: GridInteractionTableModel;
}

export interface ResolveGridHeaderAxisInput extends GridInteractionResolverPointInput {
  clampToGrid?: boolean;
}

export interface GridInteractionFrameModel {
  fillModel: GridInteractionFillModel;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableModel: GridInteractionTableModel;
  tableResizePreview: TableResizePreview | null;
}

export interface GridInteractionFrameModelInput {
  fillModel: GridInteractionFillModel;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableModel: GridInteractionTableModel;
  tableResizePreview?: TableResizePreview | null;
}

export interface GridInteractionFrameSourceSections {
  overlays: Pick<GridFrameSnapshotOverlays, "fillModel">;
  tables: GridFrameSnapshotTables;
}

export interface GridInteractionFrameModelFromSectionsInput
  extends GridInteractionFrameSourceSections {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableResizePreview?: TableResizePreview | null;
}

export interface GridInteractionFramePointInput {
  frameModel: GridInteractionFrameModel;
  point: GridHitTestPoint;
  viewport?: Pick<RenderViewport, "scrollLeft" | "scrollTop">;
}

export interface ResolveGridInteractionFrameCellHitInput extends GridInteractionFramePointInput {
  clampToGrid?: boolean;
}

export interface ResolveGridInteractionFrameTableSelectionHitInput
  extends GridInteractionFramePointInput {
  clickCount?: number;
}

export interface ResolveGridInteractionFrameHeaderAxisInput extends GridInteractionFramePointInput {
  clampToGrid?: boolean;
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

export function createGridInteractionFrameModel({
  fillModel,
  layout,
  renderTransaction,
  tableModel,
  tableResizePreview = null,
}: GridInteractionFrameModelInput): GridInteractionFrameModel {
  return {
    fillModel,
    layout,
    renderTransaction,
    tableModel,
    tableResizePreview,
  };
}

export function createGridInteractionFrameModelFromSections({
  layout,
  overlays,
  renderTransaction,
  tables,
  tableResizePreview = null,
}: GridInteractionFrameModelFromSectionsInput): GridInteractionFrameModel {
  return createGridInteractionFrameModel({
    fillModel: overlays.fillModel,
    layout,
    renderTransaction,
    tableModel: tables.tableModel,
    tableResizePreview,
  });
}

export function resolveGridCellHit({
  clampToGrid = false,
  layout,
  point,
  renderTransaction,
  viewport,
}: ResolveGridCellHitInput): CellCoord | null {
  const hit = hitTestGridInteraction({
    cell: { clampToGrid },
    layout,
    point,
    renderTransaction,
    viewport,
  });
  return hit?.kind === "cell" ? hit.cell : null;
}

export function resolveGridBodyOverlayHit({
  fillModel,
  layout,
  point,
  renderTransaction,
  tableModel,
  tableResizePreview = null,
  viewport,
}: ResolveGridBodyOverlayHitInput): GridInteractionBodyOverlayHit | null {
  const hit = hitTestGridInteraction({
    fillHandle: fillModel.editingCell ? false : {
      selection: fillModel.selection,
    },
    layout,
    point,
    renderTransaction,
    tableResize: tableModel.editingCell ? false : {
      activeCell: tableModel.activeCell,
      activeSheetId: tableModel.activeSheetId,
      preview: tableResizePreview,
      tables: tableModel.tables,
    },
    viewport,
  });
  return hit?.kind === "table-resize" || hit?.kind === "fill-handle" ? hit : null;
}

export function resolveGridTableSelectionHit({
  clickCount,
  layout,
  point,
  renderTransaction,
  tableModel,
  viewport,
}: ResolveGridTableSelectionHitInput): TableSelectionHit | null {
  const hit = hitTestGridInteraction({
    layout,
    point,
    renderTransaction,
    tableSelection: {
      activeSheetId: tableModel.activeSheetId,
      clickCount,
      tables: tableModel.tables,
    },
    viewport,
  });
  return hit?.kind === "table-selection" ? hit.tableSelection : null;
}

export function resolveGridHeaderHit({
  layout,
  point,
  renderTransaction,
  viewport,
}: GridInteractionResolverPointInput): GridHeaderHit | null {
  const hit = hitTestGridInteraction({
    header: true,
    layout,
    point,
    renderTransaction,
    viewport,
  });
  return hit?.kind === "header" ? hit.header : null;
}

export function resolveGridColumnHeaderAtPoint({
  clampToGrid = false,
  layout,
  point,
  renderTransaction,
  viewport,
}: ResolveGridHeaderAxisInput): number | null {
  return getGridHeaderColumnAtPoint({
    clampToGrid,
    layout,
    point: { x: point.x, y: 0 },
    renderTransaction,
    viewport,
  });
}

export function resolveGridRowHeaderAtPoint({
  clampToGrid = false,
  layout,
  point,
  renderTransaction,
  viewport,
}: ResolveGridHeaderAxisInput): number | null {
  return getGridHeaderRowAtPoint({
    clampToGrid,
    layout,
    point: { x: 0, y: point.y },
    renderTransaction,
    viewport,
  });
}

export function resolveGridInteractionFrameCellHit({
  clampToGrid = false,
  frameModel,
  point,
  viewport,
}: ResolveGridInteractionFrameCellHitInput): CellCoord | null {
  return resolveGridCellHit({
    clampToGrid,
    layout: frameModel.layout,
    point,
    renderTransaction: frameModel.renderTransaction,
    viewport,
  });
}

export function resolveGridInteractionFrameBodyOverlayHit({
  frameModel,
  point,
  viewport,
}: GridInteractionFramePointInput): GridInteractionBodyOverlayHit | null {
  return resolveGridBodyOverlayHit({
    fillModel: frameModel.fillModel,
    layout: frameModel.layout,
    point,
    renderTransaction: frameModel.renderTransaction,
    tableModel: frameModel.tableModel,
    tableResizePreview: frameModel.tableResizePreview,
    viewport,
  });
}

export function resolveGridInteractionFrameTableSelectionHit({
  clickCount,
  frameModel,
  point,
  viewport,
}: ResolveGridInteractionFrameTableSelectionHitInput): TableSelectionHit | null {
  return resolveGridTableSelectionHit({
    clickCount,
    layout: frameModel.layout,
    point,
    renderTransaction: frameModel.renderTransaction,
    tableModel: frameModel.tableModel,
    viewport,
  });
}

export function resolveGridInteractionFrameHeaderHit({
  frameModel,
  point,
  viewport,
}: GridInteractionFramePointInput): GridHeaderHit | null {
  return resolveGridHeaderHit({
    layout: frameModel.layout,
    point,
    renderTransaction: frameModel.renderTransaction,
    viewport,
  });
}

export function resolveGridInteractionFrameColumnHeaderAtPoint({
  clampToGrid = false,
  frameModel,
  point,
  viewport,
}: ResolveGridInteractionFrameHeaderAxisInput): number | null {
  return resolveGridColumnHeaderAtPoint({
    clampToGrid,
    layout: frameModel.layout,
    point,
    renderTransaction: frameModel.renderTransaction,
    viewport,
  });
}

export function resolveGridInteractionFrameRowHeaderAtPoint({
  clampToGrid = false,
  frameModel,
  point,
  viewport,
}: ResolveGridInteractionFrameHeaderAxisInput): number | null {
  return resolveGridRowHeaderAtPoint({
    clampToGrid,
    layout: frameModel.layout,
    point,
    renderTransaction: frameModel.renderTransaction,
    viewport,
  });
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
