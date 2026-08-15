import {
  useCallback,
  useMemo,
} from "react";
import type { DisplayLanguageSetting } from "./display-language";
import type {
  SpreadsheetSettings,
  SpreadsheetToolbarClearCommand,
  SpreadsheetToolbarClearViewModel,
  SpreadsheetToolbarCommandResult,
  SpreadsheetToolbarFilterCommand,
  SpreadsheetToolbarFilterViewModel,
  SpreadsheetToolbarFreezePaneCommand,
  SpreadsheetToolbarFreezePaneViewModel,
  SpreadsheetToolbarGridlinesCommand,
  SpreadsheetToolbarGridlinesViewModel,
  SpreadsheetToolbarMergeCommand,
  SpreadsheetToolbarMergeViewModel,
  SpreadsheetToolbarTableCommand,
  SpreadsheetToolbarTableViewModel,
  SpreadsheetToolbarSettingsCommand,
} from "./spreadsheet-ui-session";
import {
  getDisplayLanguage,
  setDisplayLanguage,
  subscribeDisplayLanguage,
} from "../store/display-language-model";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";
import { useGridFocusReturn } from "./use-grid-focus-return";

export type ToolbarClearViewModel = SpreadsheetToolbarClearViewModel;

export interface ToolbarClearActions {
  dispatchCommand: (command: SpreadsheetToolbarClearCommand) => boolean;
}

export type ToolbarClearModel = ToolbarClearViewModel & ToolbarClearActions;

export type ToolbarFilterViewModel = SpreadsheetToolbarFilterViewModel;

export interface ToolbarFilterActions {
  dispatchCommand: (command: SpreadsheetToolbarFilterCommand) => boolean;
}

export type ToolbarFilterModel = ToolbarFilterViewModel & ToolbarFilterActions;

export type ToolbarFreezePaneViewModel = SpreadsheetToolbarFreezePaneViewModel;

export interface ToolbarFreezePaneActions {
  dispatchCommand: (command: SpreadsheetToolbarFreezePaneCommand) => boolean;
}

export type ToolbarFreezePaneModel = ToolbarFreezePaneViewModel & ToolbarFreezePaneActions;

export type ToolbarGridlinesViewModel = SpreadsheetToolbarGridlinesViewModel;

export interface ToolbarGridlinesActions {
  dispatchCommand: (command: SpreadsheetToolbarGridlinesCommand) => boolean;
}

export type ToolbarGridlinesModel = ToolbarGridlinesViewModel & ToolbarGridlinesActions;

export type ToolbarMergeViewModel = SpreadsheetToolbarMergeViewModel;

export interface ToolbarMergeActions {
  dispatchCommand: (command: SpreadsheetToolbarMergeCommand) => boolean;
}

export type ToolbarMergeModel = ToolbarMergeViewModel & ToolbarMergeActions;

export interface ToolbarSettingsViewModel {
  displayLanguage: DisplayLanguageSetting;
  settings: SpreadsheetSettings;
}

export interface ToolbarSettingsActions {
  createSetSettingsCommand: (settings: Partial<SpreadsheetSettings>) => SpreadsheetToolbarSettingsCommand;
  dispatchCommand: (command: SpreadsheetToolbarSettingsCommand) => boolean;
  setDisplayLanguage: (value: DisplayLanguageSetting) => void;
}

export type ToolbarSettingsModel = ToolbarSettingsViewModel & ToolbarSettingsActions;

export type ToolbarTableViewModel = SpreadsheetToolbarTableViewModel;

export interface ToolbarTableActions {
  dispatchCommand: (command: SpreadsheetToolbarTableCommand) => boolean;
}

export type ToolbarTableModel = ToolbarTableViewModel & ToolbarTableActions;

export interface ToolbarActionsViewModel {
  clear: ToolbarClearViewModel;
  filter: ToolbarFilterViewModel;
  freeze: ToolbarFreezePaneViewModel;
  gridlines: ToolbarGridlinesViewModel;
  isEditing: boolean;
  merge: ToolbarMergeViewModel;
  settings: ToolbarSettingsViewModel;
  table: ToolbarTableViewModel;
}

export interface ToolbarActions {
  clear: ToolbarClearActions;
  filter: ToolbarFilterActions;
  freeze: ToolbarFreezePaneActions;
  gridlines: ToolbarGridlinesActions;
  merge: ToolbarMergeActions;
  settings: ToolbarSettingsActions;
  table: ToolbarTableActions;
}

export interface ToolbarActionsModel {
  actions: ToolbarActions;
  viewModel: ToolbarActionsViewModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function createToolbarActionsViewModel(): ToolbarActionsViewModel {
  const toolbar = getSession().toolbar.getActionsModel();

  return {
    clear: toolbar.clear,
    filter: toolbar.filter,
    freeze: toolbar.freeze,
    gridlines: toolbar.gridlines,
    isEditing: toolbar.isEditing,
    merge: toolbar.merge,
    settings: {
      displayLanguage: getDisplayLanguage(),
      settings: toolbar.settings.settings,
    },
    table: toolbar.table,
  };
}

function subscribeToolbarActionsViewModel(listener: () => void): () => void {
  const unsubscribeRuntime = subscribeSpreadsheetSessionRuntimeInvalidation(listener);
  const unsubscribeDisplayLanguage = subscribeDisplayLanguage(listener);

  return () => {
    unsubscribeRuntime();
    unsubscribeDisplayLanguage();
  };
}

function dispatchWithGridFocus(
  dispatchCommand: () => boolean,
  returnFocusToGrid: () => void,
): boolean {
  const result = dispatchCommand();
  if (result) returnFocusToGrid();
  return result;
}

function getCommandHandled(result: SpreadsheetToolbarCommandResult): boolean {
  return typeof result === "boolean" ? result : result.handled;
}

function createSetSettingsCommand(
  settings: Partial<SpreadsheetSettings>,
): SpreadsheetToolbarSettingsCommand {
  return {
    kind: "setToolbarSettings",
    settings,
  };
}

export function useToolbarActionsModel(): ToolbarActionsModel {
  const returnFocusToGrid = useGridFocusReturn();
  const viewModel = useFocusedExternalModel(
    subscribeToolbarActionsViewModel,
    createToolbarActionsViewModel,
  );
  const dispatchSettingsCommand = useCallback(
    (command: SpreadsheetToolbarSettingsCommand) =>
      getSession().toolbar.dispatchSettingsCommand(command),
    [],
  );
  const actions = useMemo<ToolbarActions>(() => ({
    clear: {
      dispatchCommand: (command) => dispatchWithGridFocus(
        () => getCommandHandled(getSession().toolbar.dispatchClearCommand(command)),
        returnFocusToGrid,
      ),
    },
    filter: {
      dispatchCommand: (command) => dispatchWithGridFocus(
        () => getSession().toolbar.dispatchFilterCommand(command),
        returnFocusToGrid,
      ),
    },
    freeze: {
      dispatchCommand: (command) => dispatchWithGridFocus(
        () => getSession().toolbar.dispatchFreezePaneCommand(command),
        returnFocusToGrid,
      ),
    },
    gridlines: {
      dispatchCommand: (command) => dispatchWithGridFocus(
        () => getSession().toolbar.dispatchGridlinesCommand(command),
        returnFocusToGrid,
      ),
    },
    merge: {
      dispatchCommand: (command) => dispatchWithGridFocus(
        () => getSession().toolbar.dispatchMergeCommand(command),
        returnFocusToGrid,
      ),
    },
    settings: {
      createSetSettingsCommand,
      dispatchCommand: dispatchSettingsCommand,
      setDisplayLanguage,
    },
    table: {
      dispatchCommand: (command) => dispatchWithGridFocus(
        () => getSession().toolbar.dispatchTableCommand(command),
        returnFocusToGrid,
      ),
    },
  }), [dispatchSettingsCommand, returnFocusToGrid]);

  return {
    actions,
    viewModel,
  };
}
