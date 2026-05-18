import type {
  CellCoord,
  RectBounds,
  SpreadsheetTable,
  SpreadsheetTableRemoveDuplicatesResult,
  SpreadsheetTableSortKey,
  SpreadsheetTableSortResult,
  SpreadsheetTableStyleOptions,
} from "@msheet/session";
import {
  getSpreadsheetTableVisibleBounds,
} from "@msheet/session";
import type { DisplayLanguageSetting } from "../ui/display-language";
import type {
  SpreadsheetSettings,
} from "./spreadsheet-runtime";
import {
  engine,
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
  canClearRangeFilters,
  canCreateRangeFilter,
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

function getActiveTable(): SpreadsheetTable | null {
  const runtime = session.getState();
  if (runtime.editingCell) return null;

  const { activeCell } = runtime.selection;
  const tables = Object.values(engine.getTables());
  return tables.find((table) => {
    if (table.sheetId !== runtime.activeSheetId) return false;
    const visibleBounds = getSpreadsheetTableVisibleBounds(table);
    return !!visibleBounds && isCoordInBounds(activeCell, visibleBounds);
  }) ?? null;
}

function isCoordInBounds(coord: CellCoord, bounds: RectBounds): boolean {
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}

export function createToolbarActionsViewModel(): ToolbarActionsViewModel {
  const runtime = session.getState();
  const sheet = engine.getSheet(runtime.activeSheetId);
  const settings = engine.getSettings();

  return {
    filter: {
      canClearFilters: canClearRangeFilters(),
      canCreateFilter: canCreateRangeFilter(),
    },
    freeze: {
      frozenColumns: sheet?.frozenColumns ?? 0,
      frozenRows: sheet?.frozenRows ?? 0,
    },
    isEditing: runtime.editingCell !== null,
    merge: {
      canMergeAll: session.canMergeSelection("all"),
      canMergeHorizontally: session.canMergeSelection("horizontal"),
      canMergeVertically: session.canMergeSelection("vertical"),
      hasMerge: session.hasMergeInSelection(),
      hasSingleSelectionRange: session.hasSingleSelectionRange(),
    },
    settings: {
      displayLanguage: getDisplayLanguage(),
      settings: {
        currencySymbol: settings.currencySymbol,
        dateOrderPreference: settings.dateOrderPreference,
        decimalSeparator: settings.decimalSeparator,
        functionLanguage: settings.functionLanguage,
        locale: settings.locale,
        thousandsSeparator: settings.thousandsSeparator,
      },
    },
    table: {
      activeTable: getActiveTable(),
    },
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
