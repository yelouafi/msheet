import type {
  CellCoord,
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

export interface GridRendererSessionSnapshot {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
  spillAnchor: SelectionOverlaySpillAnchor | null;
  tables: Readonly<Record<string, SpreadsheetTable>>;
}

export type CreateGridRendererInputFromSessionSnapshot<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
> = Omit<
  CreateGridRendererInput<TReadModel, TReadContext, TFilterTarget, TSort>,
  "fill" | "tables"
> & {
  sessionSnapshot: GridRendererSessionSnapshot;
};

export function createGridRendererInputFromSessionSnapshot<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
>({
  sessionSnapshot,
  ...input
}: CreateGridRendererInputFromSessionSnapshot<
  TReadModel,
  TReadContext,
  TFilterTarget,
  TSort
>): GridRendererInput<TReadModel, TReadContext, TFilterTarget, TSort> {
  return createGridRendererInput({
    ...input,
    fill: createGridRendererFillFromSessionSnapshot(sessionSnapshot),
    tables: createGridRendererTablesFromSessionSnapshot(sessionSnapshot),
  });
}

export function createGridRendererFillFromSessionSnapshot({
  editingCell,
  selection,
  spillAnchor,
}: GridRendererSessionSnapshot): GridFrameFillModel {
  return {
    editingCell,
    selection,
    spillAnchor,
  };
}

export function createGridRendererTablesFromSessionSnapshot({
  activeSheetId,
  editingCell,
  selection,
  tables,
}: GridRendererSessionSnapshot): GridRendererInputTables {
  return {
    activeCell: selection.activeCell,
    activeSheetId,
    editingCell,
    tables: Object.values(tables).filter((table) => table.sheetId === activeSheetId),
  };
}
