import type {
  SpreadsheetTable,
  SpreadsheetTableRemoveDuplicatesResult,
  SpreadsheetTableSortKey,
  SpreadsheetTableSortResult,
  SpreadsheetTableStyleOptions,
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
  clearSelectedAll,
  clearSelectedCells,
  clearSelectedFormatting,
} from "./toolbar-clear-model";
import {
  clearRangeFilters,
  createRangeFilterFromSelection,
} from "./toolbar-filter-model";
import {
  freezeFirstColumn,
  freezePanesAtActiveCell,
  freezeTopRow,
  unfreezePanes,
} from "./toolbar-freeze-pane-model";
import {
  mergeSelectedCells,
  mergeSelectedCellsHorizontally,
  mergeSelectedCellsVertically,
  splitSelectedCells,
} from "./toolbar-merge-model";
import { setSettings } from "./toolbar-settings-model";
import {
  removeTable,
  removeTableDuplicates,
  renameTable,
  setTableStyleOptions,
  setTableTotalRow,
  sortTableByColumns,
} from "./toolbar-table-model";

export interface ToolbarClearActions {
  clearSelectedAll: () => void;
  clearSelectedCells: () => void;
  clearSelectedFormatting: () => void;
}

export interface ToolbarFilterViewModel {
  canClearFilters: boolean;
  canCreateFilter: boolean;
}

export interface ToolbarFilterActions {
  clearRangeFilters: () => boolean;
  createFilterFromSelection: () => boolean;
}

export interface ToolbarFreezePaneViewModel {
  frozenColumns: number;
  frozenRows: number;
}

export interface ToolbarFreezePaneActions {
  freezeFirstColumn: () => boolean;
  freezePanesAtActiveCell: () => boolean;
  freezeTopRow: () => boolean;
  unfreezePanes: () => boolean;
}

export interface ToolbarMergeViewModel {
  canMergeAll: boolean;
  canMergeHorizontally: boolean;
  canMergeVertically: boolean;
  hasMerge: boolean;
  hasSingleSelectionRange: boolean;
}

export interface ToolbarMergeActions {
  mergeSelectedCells: () => boolean;
  mergeSelectedCellsHorizontally: () => boolean;
  mergeSelectedCellsVertically: () => boolean;
  splitSelectedCells: () => boolean;
}

export interface ToolbarSettingsViewModel {
  displayLanguage: DisplayLanguageSetting;
  settings: SpreadsheetSettings;
}

export interface ToolbarSettingsActions {
  setDisplayLanguage: (value: DisplayLanguageSetting) => void;
  setSettings: (settings: Partial<SpreadsheetSettings>) => void;
}

export interface ToolbarTableViewModel {
  activeTable: SpreadsheetTable | null;
}

export interface ToolbarTableActions {
  removeTable: (tableIdOrName: string) => boolean;
  removeTableDuplicates: (
    tableIdOrName: string,
    columnIndexes: readonly number[],
  ) => SpreadsheetTableRemoveDuplicatesResult | null;
  renameTable: (tableIdOrName: string, name: string) => boolean;
  setTableStyleOptions: (
    tableIdOrName: string,
    options: Partial<SpreadsheetTableStyleOptions>,
  ) => SpreadsheetTable | null;
  setTableTotalRow: (
    tableIdOrName: string,
    showTotals: boolean,
  ) => SpreadsheetTable | null;
  sortTableByColumns: (
    tableIdOrName: string,
    sortKeys: readonly SpreadsheetTableSortKey[],
  ) => SpreadsheetTableSortResult | null;
}

export interface ToolbarActionsViewModel {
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
    clearSelectedAll,
    clearSelectedCells,
    clearSelectedFormatting,
  },
  filter: {
    clearRangeFilters,
    createFilterFromSelection: createRangeFilterFromSelection,
  },
  freeze: {
    freezeFirstColumn,
    freezePanesAtActiveCell,
    freezeTopRow,
    unfreezePanes,
  },
  merge: {
    mergeSelectedCells,
    mergeSelectedCellsHorizontally,
    mergeSelectedCellsVertically,
    splitSelectedCells,
  },
  settings: {
    setDisplayLanguage,
    setSettings,
  },
  table: {
    removeTable,
    removeTableDuplicates,
    renameTable,
    setTableStyleOptions,
    setTableTotalRow,
    sortTableByColumns,
  },
};

export function createToolbarActionsModel(): ToolbarActionsModel {
  return {
    actions: toolbarActions,
    viewModel: createToolbarActionsViewModel(),
  };
}
