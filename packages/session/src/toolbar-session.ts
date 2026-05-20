import type { BorderPreset } from "@msheet/core/borders";
import type {
  BorderLineStyle,
  CellData,
  CellFormat,
  CellWrapStyle,
  SpreadsheetTable,
} from "@msheet/core/types";
import type { MergeSelectionMode } from "@msheet/core/merges";
import type { SpreadsheetSettings } from "@msheet/workbook";
import type { SpreadsheetPasteSpecialMode } from "./clipboard";
import type { SpreadsheetToolbarFilterCommand } from "./filter-session";
import type { SpreadsheetToolbarTableCommand } from "./table-session";

export type SpreadsheetToolbarSettings = Pick<
  SpreadsheetSettings,
  | "currencySymbol"
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export type SpreadsheetToolbarSettingsCommand = {
  kind: "setToolbarSettings";
  settings: Partial<SpreadsheetToolbarSettings>;
};

export type SpreadsheetCustomColorCommand = {
  kind: "rememberCustomColor";
  color: string;
};

export type SpreadsheetToolbarHistoryClipboardCommand =
  | {
      kind: "copy";
    }
  | {
      kind: "cut";
    }
  | {
      kind: "paste";
    }
  | {
      kind: "pasteText";
      text: string;
    }
  | {
      kind: "pasteSpecial";
      mode: SpreadsheetPasteSpecialMode;
    }
  | {
      kind: "redo";
    }
  | {
      kind: "undo";
    };

export interface SpreadsheetToolbarHistoryClipboardCommandResult {
  handled: boolean;
  clipboardText?: string;
}

export interface SpreadsheetToolbarFilterViewModel {
  canClearFilters: boolean;
  canCreateFilter: boolean;
  primary: SpreadsheetToolbarFilterPrimary;
}

export type SpreadsheetToolbarFilterPrimaryState =
  | "clearFilter"
  | "createFilter"
  | "editingUnavailable"
  | "unavailable";

export interface SpreadsheetToolbarFilterPrimary {
  active: boolean;
  command: SpreadsheetToolbarFilterCommand;
  enabled: boolean;
  state: SpreadsheetToolbarFilterPrimaryState;
}

export type SpreadsheetToolbarClearCommandKind =
  | "clearAll"
  | "clearContent"
  | "clearFormatting";

export interface SpreadsheetToolbarClearCommand {
  kind: SpreadsheetToolbarClearCommandKind;
}

export type SpreadsheetToolbarClearOptionId =
  | "all"
  | "content"
  | "formatting";

export interface SpreadsheetToolbarClearOption {
  command: SpreadsheetToolbarClearCommand;
  enabled: boolean;
  id: SpreadsheetToolbarClearOptionId;
}

export interface SpreadsheetToolbarClearViewModel {
  enabled: boolean;
  options: readonly SpreadsheetToolbarClearOption[];
  primary: SpreadsheetToolbarClearOption;
}

export type SpreadsheetToolbarFreezePaneOptionId =
  | "freeze-panes"
  | "freeze-top-row"
  | "freeze-first-column"
  | "unfreeze";

export type SpreadsheetToolbarFreezePaneCommandKind =
  | "freezePanesAtActiveCell"
  | "freezeTopRow"
  | "freezeFirstColumn"
  | "unfreezePanes";

export interface SpreadsheetToolbarFreezePaneCommand {
  kind: SpreadsheetToolbarFreezePaneCommandKind;
}

export interface SpreadsheetToolbarFreezePaneOption {
  active: boolean;
  command: SpreadsheetToolbarFreezePaneCommand;
  enabled: boolean;
  id: SpreadsheetToolbarFreezePaneOptionId;
}

export interface SpreadsheetToolbarFreezePaneViewModel {
  enabled: boolean;
  frozenColumns: number;
  frozenRows: number;
  hasFrozenPanes: boolean;
  options: readonly SpreadsheetToolbarFreezePaneOption[];
}

export type SpreadsheetToolbarMergeCommand =
  | {
      kind: "mergeSelection";
      mode: MergeSelectionMode;
    }
  | {
      kind: "splitSelection";
    };

export type SpreadsheetToolbarMergePrimaryState =
  | "allUnavailable"
  | "editingUnavailable"
  | "selectedCells"
  | "singleRangeUnavailable"
  | "splitSelection";

export type SpreadsheetToolbarMergeMenuState =
  | "available"
  | "editingUnavailable"
  | "noOptions"
  | "singleRangeUnavailable";

export interface SpreadsheetToolbarMergePrimary {
  active: boolean;
  command: SpreadsheetToolbarMergeCommand;
  enabled: boolean;
  state: SpreadsheetToolbarMergePrimaryState;
}

export interface SpreadsheetToolbarMergeMenu {
  enabled: boolean;
  state: SpreadsheetToolbarMergeMenuState;
}

export interface SpreadsheetToolbarMergeOption {
  command: SpreadsheetToolbarMergeCommand;
  enabled: boolean;
  mode: MergeSelectionMode;
}

export interface SpreadsheetToolbarMergeViewModel {
  canMergeAll: boolean;
  canMergeHorizontally: boolean;
  canMergeVertically: boolean;
  hasMerge: boolean;
  hasSingleSelectionRange: boolean;
  menu: SpreadsheetToolbarMergeMenu;
  options: readonly SpreadsheetToolbarMergeOption[];
  primary: SpreadsheetToolbarMergePrimary;
}

export interface SpreadsheetToolbarSettingsViewModel {
  settings: SpreadsheetToolbarSettings;
}

export interface SpreadsheetToolbarTableViewModel {
  activeTable: SpreadsheetTable | null;
  convertToRangeCommand: SpreadsheetToolbarTableCommand | null;
  styleOptions: SpreadsheetToolbarTableStyleOptionsViewModel | null;
}

export type SpreadsheetToolbarTableStyleOptionId =
  | "bandedColumns"
  | "bandedRows"
  | "filterButton"
  | "firstColumn"
  | "headerRow"
  | "lastColumn"
  | "totalRow";

export interface SpreadsheetToolbarTableStyleOption {
  checked: boolean;
  command: SpreadsheetToolbarTableCommand;
  enabled: boolean;
  id: SpreadsheetToolbarTableStyleOptionId;
}

export interface SpreadsheetToolbarTableStyleOptionsViewModel {
  options: readonly SpreadsheetToolbarTableStyleOption[];
}

export interface SpreadsheetToolbarActionsViewModel {
  clear: SpreadsheetToolbarClearViewModel;
  filter: SpreadsheetToolbarFilterViewModel;
  freeze: SpreadsheetToolbarFreezePaneViewModel;
  isEditing: boolean;
  merge: SpreadsheetToolbarMergeViewModel;
  settings: SpreadsheetToolbarSettingsViewModel;
  table: SpreadsheetToolbarTableViewModel;
}

export interface SpreadsheetToolbarFormattingViewModel {
  activeCellData: CellData | undefined;
  activeCellFormat: CellFormat | undefined;
  activeCellLabel: string;
  currencySymbol: SpreadsheetToolbarSettings["currencySymbol"];
  customColors: string[];
  currentDisplayFormat: string | undefined;
  currentFontFamily: string | undefined;
  currentFontSize: number;
  currentWrapStyle: CellWrapStyle;
  dateOrderPreference: SpreadsheetToolbarSettings["dateOrderPreference"];
  decimalSeparator: SpreadsheetToolbarSettings["decimalSeparator"];
  displayFormatShortcuts: readonly SpreadsheetToolbarDisplayFormatShortcut[];
  functionLanguage: SpreadsheetToolbarSettings["functionLanguage"];
  horizontalAligns: readonly SpreadsheetToolbarHorizontalAlignOption[];
  locale: SpreadsheetToolbarSettings["locale"];
  resolvedCurrencySymbol: string;
  textStyles: readonly SpreadsheetToolbarTextStyleOption[];
  thousandsSeparator: SpreadsheetToolbarSettings["thousandsSeparator"];
  verticalAligns: readonly SpreadsheetToolbarVerticalAlignOption[];
  wrapStyles: readonly SpreadsheetToolbarWrapStyleOption[];
}

export type SpreadsheetToolbarTextStyleKind =
  | "bold"
  | "italic"
  | "strikethrough"
  | "underline";

export type SpreadsheetToolbarHorizontalAlign = NonNullable<CellFormat["align"]>;
export type SpreadsheetToolbarVerticalAlign = NonNullable<CellFormat["verticalAlign"]>;

export type SpreadsheetToolbarFormattingCommand =
  | {
      kind: "setDisplayFormat";
      displayFormat: string | undefined;
    }
  | {
      kind: "setBackgroundColor";
      color: string | undefined;
    }
  | {
      kind: "setFontFamily";
      fontFamily: string | undefined;
    }
  | {
      kind: "setFontSize";
      fontSize: number | undefined;
    }
  | {
      kind: "setHorizontalAlign";
      align: SpreadsheetToolbarHorizontalAlign;
    }
  | {
      kind: "setTextColor";
      color: string | undefined;
    }
  | {
      kind: "stepDisplayFormatDecimalPlaces";
      delta: -1 | 1;
    }
  | {
      kind: "setVerticalAlign";
      verticalAlign: SpreadsheetToolbarVerticalAlign;
    }
  | {
      kind: "setWrapStyle";
      wrapStyle: CellWrapStyle;
    }
  | {
      kind: "toggleTextStyle";
      style: SpreadsheetToolbarTextStyleKind;
    };

export type SpreadsheetToolbarDisplayFormatShortcutId =
  | "currency"
  | "decreaseDecimalPlaces"
  | "increaseDecimalPlaces"
  | "percent";

export interface SpreadsheetToolbarDisplayFormatShortcut {
  active: boolean;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
  id: SpreadsheetToolbarDisplayFormatShortcutId;
}

export interface SpreadsheetToolbarHorizontalAlignOption {
  active: boolean;
  align: SpreadsheetToolbarHorizontalAlign;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
}

export interface SpreadsheetToolbarTextStyleOption {
  active: boolean;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
  style: SpreadsheetToolbarTextStyleKind;
}

export interface SpreadsheetToolbarVerticalAlignOption {
  active: boolean;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
  verticalAlign: SpreadsheetToolbarVerticalAlign;
}

export interface SpreadsheetToolbarWrapStyleOption {
  active: boolean;
  command: SpreadsheetToolbarFormattingCommand;
  enabled: boolean;
  wrapStyle: CellWrapStyle;
}

export interface SpreadsheetToolbarBorderViewModel {
  hasSelectionBorders: boolean;
  nextBorderColor: string;
  nextBorderLineStyle: BorderLineStyle;
  nextBorderWidth: number;
}

export type SpreadsheetToolbarBorderCommand =
  | {
      kind: "applyBorderPreset";
      preset: BorderPreset;
    }
  | {
      kind: "setNextBorderColor";
      color: string;
    }
  | {
      kind: "setNextBorderLineStyle";
      lineStyle: BorderLineStyle;
    }
  | {
      kind: "setNextBorderWidth";
      width: number;
    };

export interface SpreadsheetToolbarFormattingModel {
  border: SpreadsheetToolbarBorderViewModel;
  formatting: SpreadsheetToolbarFormattingViewModel;
}

export type SpreadsheetToolbarCommand =
  | SpreadsheetCustomColorCommand
  | SpreadsheetToolbarBorderCommand
  | SpreadsheetToolbarClearCommand
  | SpreadsheetToolbarFilterCommand
  | SpreadsheetToolbarFormattingCommand
  | SpreadsheetToolbarFreezePaneCommand
  | SpreadsheetToolbarHistoryClipboardCommand
  | SpreadsheetToolbarMergeCommand
  | SpreadsheetToolbarSettingsCommand
  | SpreadsheetToolbarTableCommand;

export type SpreadsheetToolbarCommandResult =
  | boolean
  | SpreadsheetToolbarHistoryClipboardCommandResult;

export interface ToolbarSessionContext {
  dispatchBorderCommand(command: unknown): boolean;
  dispatchClearCommand(command: unknown): boolean;
  dispatchCustomColorCommand(command: unknown): boolean;
  dispatchFilterCommand(command: unknown): boolean;
  dispatchFormattingCommand(command: unknown): boolean;
  dispatchFreezePaneCommand(command: unknown): boolean;
  dispatchHistoryClipboardCommand(command: unknown): SpreadsheetToolbarHistoryClipboardCommandResult;
  dispatchMergeCommand(command: unknown): boolean;
  dispatchSettingsCommand(command: unknown): boolean;
  dispatchTableCommand(command: unknown): boolean;
  executeBorderCommand(command: SpreadsheetToolbarBorderCommand): boolean;
  executeClearCommand(command: SpreadsheetToolbarClearCommand): boolean;
  executeCustomColorCommand(command: SpreadsheetCustomColorCommand): boolean;
  executeFilterCommand(command: SpreadsheetToolbarFilterCommand): boolean;
  executeFormattingCommand(command: SpreadsheetToolbarFormattingCommand): boolean;
  executeFreezePaneCommand(command: SpreadsheetToolbarFreezePaneCommand): boolean;
  executeHistoryClipboardCommand(
    command: SpreadsheetToolbarHistoryClipboardCommand,
  ): SpreadsheetToolbarHistoryClipboardCommandResult;
  executeMergeCommand(command: SpreadsheetToolbarMergeCommand): boolean;
  executeSettingsCommand(command: SpreadsheetToolbarSettingsCommand): boolean;
  executeTableCommand(command: SpreadsheetToolbarTableCommand): boolean;
  getActionsModel(): SpreadsheetToolbarActionsViewModel;
  getFormattingModel(): SpreadsheetToolbarFormattingModel;
  getSettings(): SpreadsheetToolbarSettings;
}

export interface SpreadsheetToolbarSessionApi {
  getActionsModel(): SpreadsheetToolbarActionsViewModel;
  getFormattingModel(): SpreadsheetToolbarFormattingModel;
  getSettings(): SpreadsheetToolbarSettings;
  execute(command: SpreadsheetToolbarCommand): SpreadsheetToolbarCommandResult;
  dispatch(command: unknown): SpreadsheetToolbarCommandResult;
  executeBorderCommand(command: SpreadsheetToolbarBorderCommand): boolean;
  dispatchBorderCommand(command: unknown): boolean;
  executeClearCommand(command: SpreadsheetToolbarClearCommand): boolean;
  dispatchClearCommand(command: unknown): boolean;
  executeCustomColorCommand(command: SpreadsheetCustomColorCommand): boolean;
  dispatchCustomColorCommand(command: unknown): boolean;
  executeFilterCommand(command: SpreadsheetToolbarFilterCommand): boolean;
  dispatchFilterCommand(command: unknown): boolean;
  executeFormattingCommand(command: SpreadsheetToolbarFormattingCommand): boolean;
  dispatchFormattingCommand(command: unknown): boolean;
  executeFreezePaneCommand(command: SpreadsheetToolbarFreezePaneCommand): boolean;
  dispatchFreezePaneCommand(command: unknown): boolean;
  executeHistoryClipboardCommand(
    command: SpreadsheetToolbarHistoryClipboardCommand,
  ): SpreadsheetToolbarHistoryClipboardCommandResult;
  dispatchHistoryClipboardCommand(command: unknown): SpreadsheetToolbarHistoryClipboardCommandResult;
  executeMergeCommand(command: SpreadsheetToolbarMergeCommand): boolean;
  dispatchMergeCommand(command: unknown): boolean;
  executeSettingsCommand(command: SpreadsheetToolbarSettingsCommand): boolean;
  dispatchSettingsCommand(command: unknown): boolean;
  executeTableCommand(command: SpreadsheetToolbarTableCommand): boolean;
  dispatchTableCommand(command: unknown): boolean;
}

export class ToolbarSessionFacet implements SpreadsheetToolbarSessionApi {
  constructor(private readonly context: ToolbarSessionContext) {}

  getActionsModel(): SpreadsheetToolbarActionsViewModel {
    return this.context.getActionsModel();
  }

  getFormattingModel(): SpreadsheetToolbarFormattingModel {
    return this.context.getFormattingModel();
  }

  getSettings(): SpreadsheetToolbarSettings {
    return this.context.getSettings();
  }

  execute(command: SpreadsheetToolbarCommand): SpreadsheetToolbarCommandResult {
    switch (command.kind) {
      case "applyBorderPreset":
      case "setNextBorderColor":
      case "setNextBorderLineStyle":
      case "setNextBorderWidth":
        return this.executeBorderCommand(command);
      case "clearAll":
      case "clearContent":
      case "clearFormatting":
        return this.executeClearCommand(command);
      case "clearRangeFilters":
      case "createRangeFilterFromSelection":
        return this.executeFilterCommand(command);
      case "copy":
      case "cut":
      case "paste":
      case "pasteText":
      case "pasteSpecial":
      case "redo":
      case "undo":
        return this.executeHistoryClipboardCommand(command);
      case "freezeFirstColumn":
      case "freezePanesAtActiveCell":
      case "freezeTopRow":
      case "unfreezePanes":
        return this.executeFreezePaneCommand(command);
      case "mergeSelection":
      case "splitSelection":
        return this.executeMergeCommand(command);
      case "rememberCustomColor":
        return this.executeCustomColorCommand(command);
      case "removeTable":
      case "removeTableDuplicates":
      case "renameTable":
      case "setTableStyleOption":
      case "setTableTotalRow":
      case "sortTableByColumns":
        return this.executeTableCommand(command);
      case "setToolbarSettings":
        return this.executeSettingsCommand(command);
      case "setBackgroundColor":
      case "setDisplayFormat":
      case "setFontFamily":
      case "setFontSize":
      case "setHorizontalAlign":
      case "setTextColor":
      case "setVerticalAlign":
      case "setWrapStyle":
      case "stepDisplayFormatDecimalPlaces":
      case "toggleTextStyle":
        return this.executeFormattingCommand(command);
    }
  }

  dispatch(command: unknown): SpreadsheetToolbarCommandResult {
    if (!command || typeof command !== "object" || !("kind" in command)) return false;

    switch (command.kind) {
      case "applyBorderPreset":
      case "setNextBorderColor":
      case "setNextBorderLineStyle":
      case "setNextBorderWidth":
        return this.dispatchBorderCommand(command);
      case "clearAll":
      case "clearContent":
      case "clearFormatting":
        return this.dispatchClearCommand(command);
      case "clearRangeFilters":
      case "createRangeFilterFromSelection":
        return this.dispatchFilterCommand(command);
      case "copy":
      case "cut":
      case "paste":
      case "pasteText":
      case "pasteSpecial":
      case "redo":
      case "undo":
        return this.dispatchHistoryClipboardCommand(command);
      case "freezeFirstColumn":
      case "freezePanesAtActiveCell":
      case "freezeTopRow":
      case "unfreezePanes":
        return this.dispatchFreezePaneCommand(command);
      case "mergeSelection":
      case "splitSelection":
        return this.dispatchMergeCommand(command);
      case "rememberCustomColor":
        return this.dispatchCustomColorCommand(command);
      case "removeTable":
      case "removeTableDuplicates":
      case "renameTable":
      case "setTableStyleOption":
      case "setTableTotalRow":
      case "sortTableByColumns":
        return this.dispatchTableCommand(command);
      case "setToolbarSettings":
        return this.dispatchSettingsCommand(command);
      case "setBackgroundColor":
      case "setDisplayFormat":
      case "setFontFamily":
      case "setFontSize":
      case "setHorizontalAlign":
      case "setTextColor":
      case "setVerticalAlign":
      case "setWrapStyle":
      case "stepDisplayFormatDecimalPlaces":
      case "toggleTextStyle":
        return this.dispatchFormattingCommand(command);
      default:
        return false;
    }
  }

  executeBorderCommand(command: SpreadsheetToolbarBorderCommand): boolean {
    return this.context.executeBorderCommand(command);
  }

  dispatchBorderCommand(command: unknown): boolean {
    return this.context.dispatchBorderCommand(command);
  }

  executeClearCommand(command: SpreadsheetToolbarClearCommand): boolean {
    return this.context.executeClearCommand(command);
  }

  dispatchClearCommand(command: unknown): boolean {
    return this.context.dispatchClearCommand(command);
  }

  executeCustomColorCommand(command: SpreadsheetCustomColorCommand): boolean {
    return this.context.executeCustomColorCommand(command);
  }

  dispatchCustomColorCommand(command: unknown): boolean {
    return this.context.dispatchCustomColorCommand(command);
  }

  executeFilterCommand(command: SpreadsheetToolbarFilterCommand): boolean {
    return this.context.executeFilterCommand(command);
  }

  dispatchFilterCommand(command: unknown): boolean {
    return this.context.dispatchFilterCommand(command);
  }

  executeFormattingCommand(command: SpreadsheetToolbarFormattingCommand): boolean {
    return this.context.executeFormattingCommand(command);
  }

  dispatchFormattingCommand(command: unknown): boolean {
    return this.context.dispatchFormattingCommand(command);
  }

  executeFreezePaneCommand(command: SpreadsheetToolbarFreezePaneCommand): boolean {
    return this.context.executeFreezePaneCommand(command);
  }

  dispatchFreezePaneCommand(command: unknown): boolean {
    return this.context.dispatchFreezePaneCommand(command);
  }

  executeHistoryClipboardCommand(
    command: SpreadsheetToolbarHistoryClipboardCommand,
  ): SpreadsheetToolbarHistoryClipboardCommandResult {
    return this.context.executeHistoryClipboardCommand(command);
  }

  dispatchHistoryClipboardCommand(
    command: unknown,
  ): SpreadsheetToolbarHistoryClipboardCommandResult {
    return this.context.dispatchHistoryClipboardCommand(command);
  }

  executeMergeCommand(command: SpreadsheetToolbarMergeCommand): boolean {
    return this.context.executeMergeCommand(command);
  }

  dispatchMergeCommand(command: unknown): boolean {
    return this.context.dispatchMergeCommand(command);
  }

  executeSettingsCommand(command: SpreadsheetToolbarSettingsCommand): boolean {
    return this.context.executeSettingsCommand(command);
  }

  dispatchSettingsCommand(command: unknown): boolean {
    return this.context.dispatchSettingsCommand(command);
  }

  executeTableCommand(command: SpreadsheetToolbarTableCommand): boolean {
    return this.context.executeTableCommand(command);
  }

  dispatchTableCommand(command: unknown): boolean {
    return this.context.dispatchTableCommand(command);
  }
}
