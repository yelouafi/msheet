import {
  useMemo,
} from "react";
import type {
  ToolbarActions,
  ToolbarActionsModel,
  ToolbarActionsViewModel,
} from "../store/toolbar-actions-model";
import {
  createToolbarActionsViewModel,
  subscribeToolbarActionsViewModel,
  toolbarActions,
} from "../store/toolbar-actions-model";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";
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
  const returnFocusToGrid = useGridFocusReturn();
  const viewModel = useFocusedExternalModel(
    subscribeToolbarActionsViewModel,
    createToolbarActionsViewModel,
  );
  const focusedActions = useMemo<ToolbarActions>(() => ({
    clear: {
      dispatchCommand: (command) => {
        const result = toolbarActions.clear.dispatchCommand(command);
        if (result) returnFocusToGrid();
        return result;
      },
    },
    filter: {
      dispatchCommand: (command) => {
        const result = toolbarActions.filter.dispatchCommand(command);
        if (result) returnFocusToGrid();
        return result;
      },
    },
    freeze: {
      dispatchCommand: (command) => {
        const result = toolbarActions.freeze.dispatchCommand(command);
        if (result) returnFocusToGrid();
        return result;
      },
    },
    merge: {
      dispatchCommand: (command) => {
        const result = toolbarActions.merge.dispatchCommand(command);
        if (result) returnFocusToGrid();
        return result;
      },
    },
    settings: toolbarActions.settings,
    table: {
      dispatchCommand: (command) => {
        const result = toolbarActions.table.dispatchCommand(command);
        if (result) returnFocusToGrid();
        return result;
      },
    },
  }), [returnFocusToGrid]);

  return {
    actions: focusedActions,
    viewModel,
  };
}
