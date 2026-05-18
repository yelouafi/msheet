import type {
  SpreadsheetToolbarClearCommand,
  SpreadsheetToolbarClearViewModel,
  SpreadsheetToolbarFilterCommand,
  SpreadsheetToolbarFilterViewModel,
  SpreadsheetToolbarFreezePaneCommand,
  SpreadsheetToolbarFreezePaneViewModel,
  SpreadsheetToolbarMergeCommand,
  SpreadsheetToolbarMergeViewModel,
  SpreadsheetToolbarTableCommand,
  SpreadsheetToolbarTableViewModel,
} from "@msheet/session";
import type { DisplayLanguageSetting } from "../ui/display-language";
import type {
  SpreadsheetSettings,
} from "./spreadsheet-runtime";
import {
  session,
} from "./spreadsheet-runtime";
import {
  getDisplayLanguage,
  setDisplayLanguage,
} from "./display-language-model";
import {
  dispatchToolbarClearCommand,
} from "./toolbar-clear-model";
import {
  dispatchToolbarFilterCommand,
} from "./toolbar-filter-model";
import {
  dispatchToolbarFreezePaneCommand,
} from "./toolbar-freeze-pane-model";
import {
  dispatchToolbarMergeCommand,
} from "./toolbar-merge-model";
import { setSettings } from "./toolbar-settings-model";
import {
  dispatchToolbarTableCommand,
} from "./toolbar-table-model";

export type ToolbarClearViewModel = SpreadsheetToolbarClearViewModel;

export interface ToolbarClearActions {
  dispatchCommand: (command: SpreadsheetToolbarClearCommand) => boolean;
}

export type ToolbarFilterViewModel = SpreadsheetToolbarFilterViewModel;

export interface ToolbarFilterActions {
  dispatchCommand: (command: SpreadsheetToolbarFilterCommand) => boolean;
}

export type ToolbarFreezePaneViewModel = SpreadsheetToolbarFreezePaneViewModel;

export interface ToolbarFreezePaneActions {
  dispatchCommand: (command: SpreadsheetToolbarFreezePaneCommand) => boolean;
}

export type ToolbarMergeViewModel = SpreadsheetToolbarMergeViewModel;

export interface ToolbarMergeActions {
  dispatchCommand: (command: SpreadsheetToolbarMergeCommand) => boolean;
}

export interface ToolbarSettingsViewModel {
  displayLanguage: DisplayLanguageSetting;
  settings: SpreadsheetSettings;
}

export interface ToolbarSettingsActions {
  setDisplayLanguage: (value: DisplayLanguageSetting) => void;
  setSettings: (settings: Partial<SpreadsheetSettings>) => void;
}

export type ToolbarTableViewModel = SpreadsheetToolbarTableViewModel;

export interface ToolbarTableActions {
  dispatchCommand: (command: SpreadsheetToolbarTableCommand) => boolean;
}

export interface ToolbarActionsViewModel {
  clear: ToolbarClearViewModel;
  filter: ToolbarFilterViewModel;
  freeze: ToolbarFreezePaneViewModel;
  isEditing: boolean;
  merge: ToolbarMergeViewModel;
  settings: ToolbarSettingsViewModel;
  table: ToolbarTableViewModel;
}

export interface ToolbarActions {
  clear: ToolbarClearActions;
  filter: ToolbarFilterActions;
  freeze: ToolbarFreezePaneActions;
  merge: ToolbarMergeActions;
  settings: ToolbarSettingsActions;
  table: ToolbarTableActions;
}

export interface ToolbarActionsModel {
  actions: ToolbarActions;
  viewModel: ToolbarActionsViewModel;
}

export function createToolbarActionsViewModel(): ToolbarActionsViewModel {
  const toolbar = session.getToolbarActionsViewModel();

  return {
    clear: toolbar.clear,
    filter: toolbar.filter,
    freeze: toolbar.freeze,
    isEditing: toolbar.isEditing,
    merge: toolbar.merge,
    settings: {
      displayLanguage: getDisplayLanguage(),
      settings: toolbar.settings.settings,
    },
    table: toolbar.table,
  };
}

export const toolbarActions: ToolbarActions = {
  clear: {
    dispatchCommand: dispatchToolbarClearCommand,
  },
  filter: {
    dispatchCommand: dispatchToolbarFilterCommand,
  },
  freeze: {
    dispatchCommand: dispatchToolbarFreezePaneCommand,
  },
  merge: {
    dispatchCommand: dispatchToolbarMergeCommand,
  },
  settings: {
    setDisplayLanguage,
    setSettings,
  },
  table: {
    dispatchCommand: dispatchToolbarTableCommand,
  },
};

export function createToolbarActionsModel(): ToolbarActionsModel {
  return {
    actions: toolbarActions,
    viewModel: createToolbarActionsViewModel(),
  };
}
