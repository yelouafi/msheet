import { normalizeBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  CellRange,
  SpreadsheetTableTotalFunction,
  SpreadsheetTableTotalRowCommand,
} from "@msheet/core/types";
import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import {
  createSheetOverlayDropdownModel,
  type SheetOverlayDropdownModel,
} from "./overlay-commands";
import { getSheetOverlayHostLocalRect } from "./sheet-overlay-view-model";
import type { GridRenderTransaction } from "./transaction";

const TABLE_TOTAL_PICKER_WIDTH = 22;
const TABLE_TOTAL_MENU_WIDTH = 180;
const TABLE_TOTAL_MENU_MAX_HEIGHT = 256;

export interface GridTableTotalRowOverlayColumnSource<TTotalFunction> {
  total?: {
    function?: TTotalFunction;
  } | null;
}

export interface GridTableTotalRowOverlayTableSource<TTotalFunction> {
  columns: readonly GridTableTotalRowOverlayColumnSource<TTotalFunction>[];
  id: string;
  range: CellRange;
  sheetId: string;
  showTotals?: boolean;
}

export interface GridTableTotalRowOverlayCommandModel<
  TTotalFunction extends SpreadsheetTableTotalFunction,
> {
  createSetTotalCommand: (
    totalFunction: TTotalFunction,
  ) => SpreadsheetTableTotalRowCommand;
  dispatchCommand: (command: SpreadsheetTableTotalRowCommand) => boolean;
}

export type GridTableTotalRowOverlayCommandModelFactory<
  TTotalFunction extends SpreadsheetTableTotalFunction,
> = (
  tableId: string,
  columnIndex: number,
) => GridTableTotalRowOverlayCommandModel<TTotalFunction>;

export interface CreateGridTableTotalRowOverlayViewModelInput<
  TTable extends GridTableTotalRowOverlayTableSource<TTotalFunction>,
  TTotalFunction extends SpreadsheetTableTotalFunction,
> {
  activeCell: CellCoord;
  activeSheetId: string;
  createCommandModel?: GridTableTotalRowOverlayCommandModelFactory<TTotalFunction>;
  defaultTotalFunction: TTotalFunction;
  editingCell?: CellCoord | null;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tables: readonly TTable[];
}

export interface GridTableTotalRowOverlayViewModel<
  TTable,
  TTotalFunction extends SpreadsheetTableTotalFunction,
> {
  activeCell: CellCoord;
  buttonRect: LayoutRect;
  columnIndex: number;
  commands: GridTableTotalRowOverlayCommandModel<TTotalFunction>;
  id: string;
  kind: "table-total-row-picker";
  menuRect: LayoutRect;
  table: TTable;
  tableId: string;
  totalFunction: TTotalFunction;
}

export function createGridTableTotalRowOverlayViewModel<
  TTable extends GridTableTotalRowOverlayTableSource<TTotalFunction>,
  TTotalFunction extends SpreadsheetTableTotalFunction,
>({
  activeCell,
  activeSheetId,
  createCommandModel = createDefaultGridTableTotalRowOverlayCommandModel,
  defaultTotalFunction,
  editingCell,
  layout,
  renderTransaction,
  tables,
}: CreateGridTableTotalRowOverlayViewModelInput<
  TTable,
  TTotalFunction
>): GridTableTotalRowOverlayViewModel<TTable, TTotalFunction> | null {
  if (editingCell) return null;

  for (const table of tables) {
    if (table.sheetId !== activeSheetId || table.showTotals !== true) {
      continue;
    }

    const bounds = normalizeBounds(table.range);
    if (
      activeCell.row !== bounds.bottomRight.row
      || activeCell.col < bounds.topLeft.col
      || activeCell.col > bounds.bottomRight.col
    ) {
      continue;
    }

    const columnIndex = activeCell.col - bounds.topLeft.col;
    const column = table.columns[columnIndex];
    if (!column) continue;

    const anchorRect = getCellLayoutRect(layout, activeCell);
    const dropdownModel = createTableTotalRowDropdownModel({
      anchorRect,
      renderTransaction,
    });
    if (!dropdownModel) return null;

    const buttonRect = getOverlayHostLocalRect({
      model: dropdownModel,
      rect: dropdownModel.buttonRect,
      renderTransaction,
    });
    const menuRect = getOverlayHostLocalRect({
      model: dropdownModel,
      rect: dropdownModel.menuRect,
      renderTransaction,
    });
    if (!buttonRect || !menuRect) return null;

    return {
      activeCell,
      buttonRect,
      columnIndex,
      commands: createCommandModel(table.id, columnIndex),
      id: `table-total-row-picker:${table.id}:${columnIndex}`,
      kind: "table-total-row-picker",
      menuRect,
      table,
      tableId: table.id,
      totalFunction: column.total?.function ?? defaultTotalFunction,
    };
  }

  return null;
}

export function createDefaultGridTableTotalRowOverlayCommandModel<
  TTotalFunction extends SpreadsheetTableTotalFunction,
>(
  tableId: string,
  columnIndex: number,
): GridTableTotalRowOverlayCommandModel<TTotalFunction> {
  return {
    createSetTotalCommand: (totalFunction) => ({
      kind: "setTableColumnTotal",
      tableId,
      columnIndex,
      totalFunction,
    }),
    dispatchCommand: () => false,
  };
}

function createTableTotalRowDropdownModel({
  anchorRect,
  renderTransaction,
}: {
  anchorRect: LayoutRect | null;
  renderTransaction: GridRenderTransaction;
}): SheetOverlayDropdownModel | null {
  if (!anchorRect || anchorRect.width <= 0 || anchorRect.height <= 0) {
    return null;
  }

  return createSheetOverlayDropdownModel({
    anchorRect,
    buttonHeight: getTableTotalPickerButtonHeight(anchorRect.height),
    buttonWidth: TABLE_TOTAL_PICKER_WIDTH,
    menuMaxHeight: TABLE_TOTAL_MENU_MAX_HEIGHT,
    menuWidth: TABLE_TOTAL_MENU_WIDTH,
    renderTransaction,
  });
}

function getOverlayHostLocalRect({
  model,
  rect,
  renderTransaction,
}: {
  model: SheetOverlayDropdownModel;
  rect: LayoutRect;
  renderTransaction: GridRenderTransaction;
}): LayoutRect | null {
  return getSheetOverlayHostLocalRect(renderTransaction, {
    ...model,
    rect,
  });
}

function getTableTotalPickerButtonHeight(cellHeight: number): number {
  return Math.max(18, Math.min(24, cellHeight - 2));
}
