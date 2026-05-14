import type {
  CellCoord,
  CellData,
  SelectionState,
  SpreadsheetTable,
} from "@msheet/core/types";
import type { GridFilterHeaderTarget } from "./filter-header-overlay-view-model";
import type { GridFrameFillModel } from "./grid-frame-model";
import {
  createGridRendererInput,
  type CreateGridRendererInput,
  type GridRendererInput,
  type GridRendererInputTables,
} from "./grid-renderer-input";
import type { SelectionOverlaySpillAnchor } from "./selection-overlay";
import type { CanvasCellSourceReadModel } from "./sheet-canvas-cell-model";

export interface GridRendererSessionAdapter {
  getDocumentState: () => {
    tables: Readonly<Record<string, SpreadsheetTable>>;
  };
  getState: () => {
    activeSheetId: string;
    editingCell: CellCoord | null;
    selection: SelectionState;
  };
  getStoredCellData: (
    row: number,
    col: number,
    sheetId?: string,
  ) => CellData | undefined;
}

export type CreateGridRendererInputFromSessionAdapter<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
> = Omit<
  CreateGridRendererInput<TReadModel, TReadContext, TFilterTarget, TSort>,
  "fill" | "tables"
> & {
  sessionAdapter: GridRendererSessionAdapter;
};

export function createGridRendererInputFromSessionAdapter<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
>({
  sessionAdapter,
  ...input
}: CreateGridRendererInputFromSessionAdapter<
  TReadModel,
  TReadContext,
  TFilterTarget,
  TSort
>): GridRendererInput<TReadModel, TReadContext, TFilterTarget, TSort> {
  return createGridRendererInput({
    ...input,
    fill: createGridRendererFillFromSessionAdapter(sessionAdapter),
    tables: createGridRendererTablesFromSessionAdapter(sessionAdapter),
  });
}

export function createGridRendererFillFromSessionAdapter(
  sessionAdapter: GridRendererSessionAdapter,
): GridFrameFillModel {
  const { editingCell, selection } = sessionAdapter.getState();

  return {
    editingCell,
    selection,
    spillAnchor: getSelectionSpillAnchor(sessionAdapter),
  };
}

export function createGridRendererTablesFromSessionAdapter(
  sessionAdapter: GridRendererSessionAdapter,
): GridRendererInputTables {
  const { activeSheetId, editingCell, selection } = sessionAdapter.getState();
  const { tables } = sessionAdapter.getDocumentState();

  return {
    activeCell: selection.activeCell,
    activeSheetId,
    editingCell,
    tables: Object.values(tables).filter((table) => table.sheetId === activeSheetId),
  };
}

function getSelectionSpillAnchor(
  sessionAdapter: GridRendererSessionAdapter,
): SelectionOverlaySpillAnchor | null {
  const { activeSheetId, selection } = sessionAdapter.getState();
  const { activeCell } = selection;
  const activeCellData = sessionAdapter.getStoredCellData(
    activeCell.row,
    activeCell.col,
    activeSheetId,
  );
  const spillAnchorCoord = activeCellData?.spill?.kind === "anchor"
    ? activeCell
    : activeCellData?.spill?.kind === "child"
      ? activeCellData.spill.anchor
      : null;
  if (!spillAnchorCoord) return null;

  const spillAnchorCell = areCellCoordsEqual(spillAnchorCoord, activeCell)
    ? activeCellData
    : sessionAdapter.getStoredCellData(
        spillAnchorCoord.row,
        spillAnchorCoord.col,
        activeSheetId,
      );
  const spillAnchorState = spillAnchorCell?.spill?.kind === "anchor"
    ? spillAnchorCell.spill
    : null;
  if (!spillAnchorState) return null;

  return {
    coord: { ...spillAnchorCoord },
    state: {
      height: spillAnchorState.height,
      width: spillAnchorState.width,
    },
  };
}

function areCellCoordsEqual(left: CellCoord, right: CellCoord): boolean {
  return left.row === right.row && left.col === right.col;
}
