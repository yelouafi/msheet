import type {
  ToolbarActions,
  ToolbarActionsModel,
  ToolbarActionsViewModel,
} from "../store/toolbar-actions-model";
import { createToolbarActionsModel } from "../store/toolbar-actions-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useGridFocusReturn } from "./use-grid-focus-return";

export type ToolbarActionsStoreBridge = ToolbarActionsModel;
export type ToolbarClearStoreBridge = ToolbarActions["clear"];
export type ToolbarFilterStoreBridge =
  ToolbarActionsViewModel["filter"] & ToolbarActions["filter"];
export type ToolbarFreezePaneStoreBridge =
  ToolbarActionsViewModel["freeze"] & ToolbarActions["freeze"];
export type ToolbarMergeStoreBridge =
  ToolbarActionsViewModel["merge"] & ToolbarActions["merge"];
export type ToolbarSettingsStoreBridge =
  ToolbarActionsViewModel["settings"] & ToolbarActions["settings"];
export type ToolbarTableStoreBridge =
  ToolbarActionsViewModel["table"] & ToolbarActions["table"];

export function useToolbarActionsStoreBridge(): ToolbarActionsStoreBridge {
  useSpreadsheetStore();

  const returnFocusToGrid = useGridFocusReturn();
  const model = createToolbarActionsModel();
  const { actions } = model;
  const focusedActions: ToolbarActions = {
    clear: {
      clearSelectedAll: () => {
        actions.clear.clearSelectedAll();
        returnFocusToGrid();
      },
      clearSelectedCells: () => {
        actions.clear.clearSelectedCells();
        returnFocusToGrid();
      },
      clearSelectedFormatting: () => {
        actions.clear.clearSelectedFormatting();
        returnFocusToGrid();
      },
    },
    filter: {
      clearRangeFilters: () => {
        const result = actions.filter.clearRangeFilters();
        if (result) returnFocusToGrid();
        return result;
      },
      createFilterFromSelection: () => {
        const result = actions.filter.createFilterFromSelection();
        if (result) returnFocusToGrid();
        return result;
      },
    },
    freeze: actions.freeze,
    merge: {
      mergeSelectedCells: () => {
        const result = actions.merge.mergeSelectedCells();
        returnFocusToGrid();
        return result;
      },
      mergeSelectedCellsHorizontally: () => {
        const result = actions.merge.mergeSelectedCellsHorizontally();
        returnFocusToGrid();
        return result;
      },
      mergeSelectedCellsVertically: () => {
        const result = actions.merge.mergeSelectedCellsVertically();
        returnFocusToGrid();
        return result;
      },
      splitSelectedCells: () => {
        const result = actions.merge.splitSelectedCells();
        returnFocusToGrid();
        return result;
      },
    },
    settings: actions.settings,
    table: {
      removeTable: (...args) => {
        const result = actions.table.removeTable(...args);
        if (result) returnFocusToGrid();
        return result;
      },
      removeTableDuplicates: (...args) => {
        const result = actions.table.removeTableDuplicates(...args);
        if (result) returnFocusToGrid();
        return result;
      },
      renameTable: actions.table.renameTable,
      setTableStyleOptions: (...args) => {
        const result = actions.table.setTableStyleOptions(...args);
        returnFocusToGrid();
        return result;
      },
      setTableTotalRow: (...args) => {
        const result = actions.table.setTableTotalRow(...args);
        returnFocusToGrid();
        return result;
      },
      sortTableByColumns: (...args) => {
        const result = actions.table.sortTableByColumns(...args);
        if (result) returnFocusToGrid();
        return result;
      },
    },
  };

  return {
    actions: focusedActions,
    viewModel: model.viewModel,
  };
}
