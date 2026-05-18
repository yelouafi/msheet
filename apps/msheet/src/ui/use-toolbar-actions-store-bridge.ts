import type {
  ToolbarActions,
  ToolbarActionsModel,
  ToolbarActionsViewModel,
} from "../store/toolbar-actions-model";
import { createToolbarActionsModel } from "../store/toolbar-actions-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useGridFocusReturn } from "./use-grid-focus-return";

export type ToolbarActionsStoreBridge = ToolbarActionsModel;
export type ToolbarClearStoreBridge =
  ToolbarActionsViewModel["clear"] & ToolbarActions["clear"];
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
      dispatchCommand: (command) => {
        const result = actions.clear.dispatchCommand(command);
        if (result) returnFocusToGrid();
        return result;
      },
    },
    filter: {
      dispatchCommand: (command) => {
        const result = actions.filter.dispatchCommand(command);
        if (result) returnFocusToGrid();
        return result;
      },
    },
    freeze: {
      dispatchCommand: (command) => {
        const result = actions.freeze.dispatchCommand(command);
        if (result) returnFocusToGrid();
        return result;
      },
    },
    merge: {
      dispatchCommand: (command) => {
        const result = actions.merge.dispatchCommand(command);
        if (result) returnFocusToGrid();
        return result;
      },
    },
    settings: actions.settings,
    table: {
      dispatchCommand: (command) => {
        const result = actions.table.dispatchCommand(command);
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
