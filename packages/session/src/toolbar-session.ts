import {
  createBorderEdgeKey,
  createBorderStyle,
  getBorderEdgeRefsForSide,
  getBorderEdgeOwnerForSide,
  getBorderSidesForPreset,
  hasBorderEdgesInBounds,
  normalizeBorderColor,
  normalizeBorderLineStyle,
  normalizeBorderWidth,
  type BorderPreset,
  type BorderSide,
} from "@msheet/core/borders";
import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import {
  CLEAR_CELL_FORMAT_PATCH,
  DEFAULT_CELL_FONT_SIZE,
} from "@msheet/core/cell-format";
import { cellKey, coordToLabel } from "@msheet/core/cell-address";
import { getSelectionBounds, iterateSelection } from "@msheet/core/selection";
import type {
  BorderLineStyle,
  BorderStyle,
  CellCoord,
  CellData,
  CellFormat,
  CellWrapStyle,
  SelectionRange,
  SelectionState,
  SpreadsheetTable,
} from "@msheet/core/types";
import type { MergeSelectionMode } from "@msheet/core/merges";
import {
  getWorkbookRangeMutationEffect,
  type CellWriteResult,
  type SpreadsheetSettings,
  type WorkbookMutationEffect,
  type WorkbookReadView,
} from "@msheet/workbook";
import {
  isSpreadsheetPasteSpecialMode,
  isSpreadsheetPasteSpecialOptions,
  type SpreadsheetClipboard,
  type SpreadsheetPasteSpecialMode,
  type SpreadsheetPasteSpecialOptions,
} from "./clipboard";
import type { SpreadsheetToolbarFilterCommand } from "./filter-session";
import type { SessionKernel } from "./session-kernel";
import type { SpreadsheetToolbarTableCommand } from "./table-session";
import {
  DISPLAY_FORMAT_PERCENT_VALUE,
  getCurrencyDisplayFormatValue,
  getResolvedCurrencySymbol,
  stepDisplayFormatDecimalPlaces,
} from "./display-format-menu";
import {
  conditionalFormatRulesIntersectRanges as doConditionalFormatRulesIntersectRanges,
  normalizeConditionalFormatRanges as normalizeConditionalFormatRangesForGrid,
} from "./conditional-format-ranges";
import { getMergeBounds } from "@msheet/core/merges";
import { normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
import type { SpreadsheetDataValidationFeedbackReadModel } from "./data-validation-session";
import type { SpreadsheetClipboardPasteResult } from "./clipboard-actions";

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
      kind: "pasteSpecial";
      options: SpreadsheetPasteSpecialOptions;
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
  writeResult?: SpreadsheetClipboardPasteResult;
}

export interface SpreadsheetToolbarClearCommandResult {
  handled: boolean;
  writeResult: CellWriteResult;
}

function createPasteCommandResult(
  writeResult: SpreadsheetClipboardPasteResult,
): SpreadsheetToolbarHistoryClipboardCommandResult {
  return {
    handled: writeResult.ok,
    ...(!writeResult.ok || (writeResult.warnings?.length ?? 0) > 0
      ? { writeResult }
      : {}),
  };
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

export interface SpreadsheetToolbarGridlinesCommand {
  kind: "setWorksheetGridlines";
  showGridlines: boolean;
}

export interface SpreadsheetToolbarGridlinesViewModel {
  checked: boolean;
  command: SpreadsheetToolbarGridlinesCommand;
  enabled: boolean;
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
  gridlines: SpreadsheetToolbarGridlinesViewModel;
  isEditing: boolean;
  merge: SpreadsheetToolbarMergeViewModel;
  settings: SpreadsheetToolbarSettingsViewModel;
  table: SpreadsheetToolbarTableViewModel;
}

export interface SpreadsheetToolbarFormattingViewModel {
  activeCellData: WorkbookReadView<CellData> | undefined;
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
  | SpreadsheetToolbarGridlinesCommand
  | SpreadsheetToolbarHistoryClipboardCommand
  | SpreadsheetToolbarMergeCommand
  | SpreadsheetToolbarSettingsCommand
  | SpreadsheetToolbarTableCommand;

export type SpreadsheetToolbarCommandResult =
  | boolean
  | SpreadsheetToolbarHistoryClipboardCommandResult
  | SpreadsheetToolbarClearCommandResult;

const ALL_BORDER_SIDES: BorderSide[] = ["top", "right", "bottom", "left"];

interface SelectedCellUnit {
  anchor: CellCoord;
  bounds: RectBounds;
}

export interface ToolbarSessionState {
  activeSheetId: string;
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  editingCell: CellCoord | null;
  nextBorderColor: string;
  nextBorderLineStyle: BorderLineStyle;
  nextBorderWidth: number;
  selection: SelectionState;
}

export type ToolbarSessionStatePatch = Partial<ToolbarSessionState>;

export interface ToolbarSessionContext
  extends SessionKernel<ToolbarSessionState, ToolbarSessionStatePatch> {
  canClearRangeFilters(): boolean;
  canCreateRangeFilter(): boolean;
  copy(): void;
  copySelectionAsTSV(): string;
  cut(): void;
  buildSelectionState(anchor: CellCoord, extent: CellCoord): SelectionState;
  dispatchFilterCommand(command: unknown): boolean;
  dispatchTableCommand(command: unknown): boolean;
  executeFilterCommand(command: SpreadsheetToolbarFilterCommand): boolean;
  executeTableCommand(command: SpreadsheetToolbarTableCommand): boolean;
  getActiveTable(): SpreadsheetTable | null;
  paste(): SpreadsheetClipboardPasteResult;
  pasteSpecial(
    input: SpreadsheetPasteSpecialMode | SpreadsheetPasteSpecialOptions,
  ): CellWriteResult;
  pasteText(text: string): CellWriteResult;
  redo(): void;
  setDataValidationFeedback(feedback: SpreadsheetDataValidationFeedbackReadModel | null): void;
  setSelectionFocus(coord: CellCoord): void;
  undo(): void;
  withCellRangeHistoryResult<T>(
    sheetId: string,
    range: SelectionRange,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
  withRangeMutationHistoryResult<T>(
    sheetId: string,
    range: SelectionRange,
    effect: WorkbookMutationEffect,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetToolbarSessionApi {
  getActionsModel(): SpreadsheetToolbarActionsViewModel;
  getFormattingModel(): SpreadsheetToolbarFormattingModel;
  getSettings(): SpreadsheetToolbarSettings;
  execute(command: SpreadsheetToolbarCommand): SpreadsheetToolbarCommandResult;
  dispatch(command: unknown): SpreadsheetToolbarCommandResult;
  canMergeSelection(mode?: MergeSelectionMode): boolean;
  hasBorderInSelection(): boolean;
  hasMergeInSelection(): boolean;
  setNextBorderColor(color: string): void;
  setNextBorderWidth(width: number): void;
  setNextBorderLineStyle(lineStyle: BorderLineStyle): void;
  applyBorderPreset(preset: BorderPreset): void;
  executeBorderCommand(command: SpreadsheetToolbarBorderCommand): boolean;
  dispatchBorderCommand(command: unknown): boolean;
  clearSelection(): CellWriteResult;
  clearSelectedAll(): CellWriteResult;
  clearSelectedFormatting(): CellWriteResult;
  executeClearCommand(command: SpreadsheetToolbarClearCommand): SpreadsheetToolbarCommandResult;
  dispatchClearCommand(command: unknown): SpreadsheetToolbarCommandResult;
  executeCustomColorCommand(command: SpreadsheetCustomColorCommand): boolean;
  dispatchCustomColorCommand(command: unknown): boolean;
  executeFilterCommand(command: SpreadsheetToolbarFilterCommand): boolean;
  dispatchFilterCommand(command: unknown): boolean;
  formatSelectedCells(format: Partial<CellFormat>): void;
  toggleFormat(kind: SpreadsheetToolbarTextStyleKind): void;
  executeFormattingCommand(command: SpreadsheetToolbarFormattingCommand): boolean;
  dispatchFormattingCommand(command: unknown): boolean;
  setFreezePanes(frozenRows: number, frozenColumns: number): boolean;
  freezeTopRow(): boolean;
  freezeFirstColumn(): boolean;
  freezePanesAtActiveCell(): boolean;
  unfreezePanes(): boolean;
  executeFreezePaneCommand(command: SpreadsheetToolbarFreezePaneCommand): boolean;
  dispatchFreezePaneCommand(command: unknown): boolean;
  setWorksheetGridlines(showGridlines: boolean): boolean;
  executeGridlinesCommand(command: SpreadsheetToolbarGridlinesCommand): boolean;
  dispatchGridlinesCommand(command: unknown): boolean;
  executeHistoryClipboardCommand(
    command: SpreadsheetToolbarHistoryClipboardCommand,
  ): SpreadsheetToolbarHistoryClipboardCommandResult;
  dispatchHistoryClipboardCommand(command: unknown): SpreadsheetToolbarHistoryClipboardCommandResult;
  mergeSelection(mode?: MergeSelectionMode): boolean;
  splitSelection(): boolean;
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
    const state = this.context.getState();
    const sheet = this.context.engine.getSheet(state.activeSheetId);
    const frozenColumns = sheet?.frozenColumns ?? 0;
    const frozenRows = sheet?.frozenRows ?? 0;
    const isEditing = state.editingCell !== null;
    const showGridlines = sheet?.showGridlines !== false;
    const activeTable = this.context.getActiveTable();

    return {
      clear: this.createClearViewModel(isEditing),
      filter: this.createFilterViewModel(isEditing),
      freeze: this.createFreezePaneViewModel(frozenRows, frozenColumns, isEditing),
      gridlines: {
        checked: showGridlines,
        command: {
          kind: "setWorksheetGridlines",
          showGridlines: !showGridlines,
        },
        enabled: Boolean(sheet) && !isEditing,
      },
      isEditing,
      merge: this.createMergeViewModel(isEditing),
      settings: {
        settings: this.getSettings(),
      },
      table: {
        activeTable,
        convertToRangeCommand: activeTable
          ? { kind: "removeTable", tableId: activeTable.id }
          : null,
        styleOptions: this.createTableStyleOptionsViewModel(activeTable),
      },
    };
  }

  getFormattingModel(): SpreadsheetToolbarFormattingModel {
    const state = this.context.getState();
    const toolbarSettings = this.getSettings();
    const activeCellData = this.getActiveCellData();
    const activeCellFormat = activeCellData?.format;
    const resolvedCurrencySymbol = getResolvedCurrencySymbol(
      toolbarSettings.locale,
      toolbarSettings.currencySymbol,
    );

    return {
      border: {
        hasSelectionBorders: this.hasBorderInSelection(),
        nextBorderColor: state.nextBorderColor,
        nextBorderLineStyle: state.nextBorderLineStyle,
        nextBorderWidth: state.nextBorderWidth,
      },
      formatting: {
        activeCellData,
        activeCellFormat,
        activeCellLabel: coordToLabel(state.selection.activeCell),
        currencySymbol: toolbarSettings.currencySymbol,
        customColors: this.context.engine.getCustomColors(),
        currentDisplayFormat: activeCellFormat?.displayFormat,
        currentFontFamily: activeCellFormat?.fontFamily,
        currentFontSize: activeCellFormat?.fontSize ?? DEFAULT_CELL_FONT_SIZE,
        currentWrapStyle: activeCellFormat?.wrapStyle ?? "overflow",
        dateOrderPreference: toolbarSettings.dateOrderPreference,
        decimalSeparator: toolbarSettings.decimalSeparator,
        displayFormatShortcuts: this.createDisplayFormatShortcuts(
          activeCellFormat,
          resolvedCurrencySymbol,
        ),
        functionLanguage: toolbarSettings.functionLanguage,
        horizontalAligns: this.createHorizontalAlignOptions(activeCellFormat),
        locale: toolbarSettings.locale,
        resolvedCurrencySymbol,
        textStyles: this.createTextStyleOptions(activeCellFormat),
        thousandsSeparator: toolbarSettings.thousandsSeparator,
        verticalAligns: this.createVerticalAlignOptions(activeCellFormat),
        wrapStyles: this.createWrapStyleOptions(activeCellFormat),
      },
    };
  }

  getSettings(): SpreadsheetToolbarSettings {
    const {
      currencySymbol,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.context.engine.getSettings();

    return {
      currencySymbol,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    };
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
      case "setWorksheetGridlines":
        return this.executeGridlinesCommand(command);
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
      case "setWorksheetGridlines":
        return this.dispatchGridlinesCommand(command);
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

  private getActiveCellData(): WorkbookReadView<CellData> | undefined {
    const state = this.context.getState();
    const { activeCell } = state.selection;
    return this.context.engine.getCellData(
      state.activeSheetId,
      activeCell.row,
      activeCell.col,
    );
  }

  private createClearViewModel(isEditing: boolean): SpreadsheetToolbarClearViewModel {
    const enabled = !isEditing;
    const options: SpreadsheetToolbarClearOption[] = [
      {
        command: { kind: "clearContent" },
        enabled,
        id: "content",
      },
      {
        command: { kind: "clearFormatting" },
        enabled,
        id: "formatting",
      },
      {
        command: { kind: "clearAll" },
        enabled,
        id: "all",
      },
    ];

    return {
      enabled,
      options,
      primary: options[1],
    };
  }

  private createFilterViewModel(isEditing: boolean): SpreadsheetToolbarFilterViewModel {
    const canClearFilters = this.context.canClearRangeFilters();
    const canCreateFilter = this.context.canCreateRangeFilter();
    const active = canClearFilters;
    const enabled = !isEditing && (canClearFilters || canCreateFilter);
    const state: SpreadsheetToolbarFilterPrimaryState = isEditing
      ? "editingUnavailable"
      : canClearFilters
        ? "clearFilter"
        : canCreateFilter
          ? "createFilter"
          : "unavailable";
    const command: SpreadsheetToolbarFilterCommand = canClearFilters
      ? { kind: "clearRangeFilters" }
      : { kind: "createRangeFilterFromSelection" };

    return {
      canClearFilters,
      canCreateFilter,
      primary: {
        active,
        command,
        enabled,
        state,
      },
    };
  }

  private createFreezePaneViewModel(
    frozenRows: number,
    frozenColumns: number,
    isEditing: boolean,
  ): SpreadsheetToolbarFreezePaneViewModel {
    const enabled = !isEditing;
    const hasFrozenPanes = frozenRows > 0 || frozenColumns > 0;

    return {
      enabled,
      frozenColumns,
      frozenRows,
      hasFrozenPanes,
      options: [
        {
          active: frozenRows > 0 && frozenColumns > 0,
          command: { kind: "freezePanesAtActiveCell" },
          enabled,
          id: "freeze-panes",
        },
        {
          active: frozenRows === 1 && frozenColumns === 0,
          command: { kind: "freezeTopRow" },
          enabled,
          id: "freeze-top-row",
        },
        {
          active: frozenRows === 0 && frozenColumns === 1,
          command: { kind: "freezeFirstColumn" },
          enabled,
          id: "freeze-first-column",
        },
        {
          active: false,
          command: { kind: "unfreezePanes" },
          enabled: enabled && hasFrozenPanes,
          id: "unfreeze",
        },
      ],
    };
  }

  private hasSingleSelectionRange(): boolean {
    return this.context.getState().selection.ranges.length === 1;
  }

  private getSelectionBounds(): RectBounds {
    return normalizeBounds(getSelectionBounds(this.context.getState().selection));
  }

  canMergeSelection(mode: MergeSelectionMode = "all"): boolean {
    if (!this.hasSingleSelectionRange()) return false;

    const result = this.context.engine.canMergeRange(
      this.context.getState().activeSheetId,
      this.getSelectionBounds(),
      mode,
    );
    return result.ok && result.changed !== false;
  }

  hasMergeInSelection(): boolean {
    if (!this.hasSingleSelectionRange()) return false;
    return this.context.engine.hasMergeInRange(
      this.context.getState().activeSheetId,
      this.getSelectionBounds(),
    );
  }

  private createMergeViewModel(isEditing: boolean): SpreadsheetToolbarMergeViewModel {
    const hasSingleSelectionRange = this.hasSingleSelectionRange();
    const rawCanMergeAll = this.canMergeSelection("all");
    const rawCanMergeHorizontally = this.canMergeSelection("horizontal");
    const rawCanMergeVertically = this.canMergeSelection("vertical");
    const rawHasMerge = this.hasMergeInSelection();
    const enabled = !isEditing;
    const canMergeAll = enabled && rawCanMergeAll;
    const canMergeHorizontally = enabled && rawCanMergeHorizontally;
    const canMergeVertically = enabled && rawCanMergeVertically;
    const hasMerge = enabled && rawHasMerge;
    const canOpenMenu =
      enabled &&
      hasSingleSelectionRange &&
      (rawCanMergeAll || rawCanMergeHorizontally || rawCanMergeVertically);
    const primaryCommand: SpreadsheetToolbarMergeCommand = rawHasMerge
      ? { kind: "splitSelection" }
      : { kind: "mergeSelection", mode: "all" };
    const primaryState: SpreadsheetToolbarMergePrimaryState = isEditing
      ? "editingUnavailable"
      : rawHasMerge
        ? "splitSelection"
        : !hasSingleSelectionRange
          ? "singleRangeUnavailable"
          : rawCanMergeAll
            ? "selectedCells"
            : "allUnavailable";
    const menuState: SpreadsheetToolbarMergeMenuState = isEditing
      ? "editingUnavailable"
      : !hasSingleSelectionRange
        ? "singleRangeUnavailable"
        : canOpenMenu
          ? "available"
          : "noOptions";

    return {
      canMergeAll,
      canMergeHorizontally,
      canMergeVertically,
      hasMerge,
      hasSingleSelectionRange,
      menu: {
        enabled: canOpenMenu,
        state: menuState,
      },
      options: [
        {
          command: { kind: "mergeSelection", mode: "all" },
          enabled: canMergeAll,
          mode: "all",
        },
        {
          command: { kind: "mergeSelection", mode: "horizontal" },
          enabled: canMergeHorizontally,
          mode: "horizontal",
        },
        {
          command: { kind: "mergeSelection", mode: "vertical" },
          enabled: canMergeVertically,
          mode: "vertical",
        },
      ],
      primary: {
        active: hasMerge,
        command: primaryCommand,
        enabled: enabled && (rawHasMerge || rawCanMergeAll),
        state: primaryState,
      },
    };
  }

  private createTableStyleOptionsViewModel(
    table: SpreadsheetTable | null,
  ): SpreadsheetToolbarTableStyleOptionsViewModel | null {
    if (!table) return null;

    const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
    const tableId = table.id;

    return {
      options: [
        {
          checked: style.showHeaderRow,
          command: {
            kind: "setTableStyleOption",
            option: "showHeaderRow",
            tableId,
            value: !style.showHeaderRow,
          },
          enabled: table.hasHeaders,
          id: "headerRow",
        },
        {
          checked: !!table.showTotals,
          command: {
            kind: "setTableTotalRow",
            tableId,
            value: !table.showTotals,
          },
          enabled: true,
          id: "totalRow",
        },
        {
          checked: style.bandedRows,
          command: {
            kind: "setTableStyleOption",
            option: "bandedRows",
            tableId,
            value: !style.bandedRows,
          },
          enabled: true,
          id: "bandedRows",
        },
        {
          checked: style.bandedColumns,
          command: {
            kind: "setTableStyleOption",
            option: "bandedColumns",
            tableId,
            value: !style.bandedColumns,
          },
          enabled: true,
          id: "bandedColumns",
        },
        {
          checked: style.firstColumn,
          command: {
            kind: "setTableStyleOption",
            option: "firstColumn",
            tableId,
            value: !style.firstColumn,
          },
          enabled: true,
          id: "firstColumn",
        },
        {
          checked: style.lastColumn,
          command: {
            kind: "setTableStyleOption",
            option: "lastColumn",
            tableId,
            value: !style.lastColumn,
          },
          enabled: true,
          id: "lastColumn",
        },
        {
          checked: style.showFilterButtons,
          command: {
            kind: "setTableStyleOption",
            option: "showFilterButtons",
            tableId,
            value: !style.showFilterButtons,
          },
          enabled: style.showHeaderRow,
          id: "filterButton",
        },
      ],
    };
  }

  private createDisplayFormatShortcuts(
    activeCellFormat: CellFormat | undefined,
    currencySymbol: string,
  ): SpreadsheetToolbarDisplayFormatShortcut[] {
    const currentDisplayFormat = activeCellFormat?.displayFormat;
    const currencyDisplayFormat = getCurrencyDisplayFormatValue(currencySymbol);
    const currencyRoundedDisplayFormat = getCurrencyDisplayFormatValue(currencySymbol, true);

    return [
      {
        active: currentDisplayFormat === currencyDisplayFormat
          || currentDisplayFormat === currencyRoundedDisplayFormat,
        command: {
          kind: "setDisplayFormat",
          displayFormat: currencyDisplayFormat,
        },
        enabled: true,
        id: "currency",
      },
      {
        active: currentDisplayFormat === DISPLAY_FORMAT_PERCENT_VALUE,
        command: {
          kind: "setDisplayFormat",
          displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        },
        enabled: true,
        id: "percent",
      },
      {
        active: false,
        command: {
          kind: "stepDisplayFormatDecimalPlaces",
          delta: -1,
        },
        enabled: true,
        id: "decreaseDecimalPlaces",
      },
      {
        active: false,
        command: {
          kind: "stepDisplayFormatDecimalPlaces",
          delta: 1,
        },
        enabled: true,
        id: "increaseDecimalPlaces",
      },
    ];
  }

  private createHorizontalAlignOptions(
    activeCellFormat: CellFormat | undefined,
  ): SpreadsheetToolbarHorizontalAlignOption[] {
    return (["left", "center", "right"] as const).map((align) => ({
      active: activeCellFormat?.align === align,
      align,
      command: { kind: "setHorizontalAlign", align },
      enabled: true,
    }));
  }

  private createTextStyleOptions(
    activeCellFormat: CellFormat | undefined,
  ): SpreadsheetToolbarTextStyleOption[] {
    return [
      {
        active: !!activeCellFormat?.bold,
        command: { kind: "toggleTextStyle", style: "bold" },
        enabled: true,
        style: "bold",
      },
      {
        active: !!activeCellFormat?.italic,
        command: { kind: "toggleTextStyle", style: "italic" },
        enabled: true,
        style: "italic",
      },
      {
        active: !!activeCellFormat?.underline,
        command: { kind: "toggleTextStyle", style: "underline" },
        enabled: true,
        style: "underline",
      },
      {
        active: !!activeCellFormat?.strikethrough,
        command: { kind: "toggleTextStyle", style: "strikethrough" },
        enabled: true,
        style: "strikethrough",
      },
    ];
  }

  private createVerticalAlignOptions(
    activeCellFormat: CellFormat | undefined,
  ): SpreadsheetToolbarVerticalAlignOption[] {
    return (["top", "middle", "bottom"] as const).map((verticalAlign) => ({
      active: activeCellFormat?.verticalAlign === verticalAlign,
      command: { kind: "setVerticalAlign", verticalAlign },
      enabled: true,
      verticalAlign,
    }));
  }

  private createWrapStyleOptions(
    activeCellFormat: CellFormat | undefined,
  ): SpreadsheetToolbarWrapStyleOption[] {
    const currentWrapStyle = activeCellFormat?.wrapStyle ?? "overflow";
    return (["overflow", "wrap", "clip"] as const).map((wrapStyle) => ({
      active: currentWrapStyle === wrapStyle,
      command: { kind: "setWrapStyle", wrapStyle },
      enabled: true,
      wrapStyle,
    }));
  }

  private getSelectedCellUnits(): SelectedCellUnit[] {
    const state = this.context.getState();
    const sheet = this.context.engine.getSheet(state.activeSheetId);
    if (!sheet) return [];

    const units = new Map<string, SelectedCellUnit>();
    for (const coord of iterateSelection(state.selection)) {
      const anchor = this.context.engine.getResolvedCoord(state.activeSheetId, coord);
      const key = cellKey(anchor.row, anchor.col);
      if (units.has(key)) continue;
      units.set(key, {
        anchor,
        bounds: getMergeBounds(sheet, anchor),
      });
    }

    return [...units.values()];
  }

  private getContainingSelectionBounds(bounds: RectBounds): RectBounds {
    const { selection } = this.context.getState();
    for (let index = selection.ranges.length - 1; index >= 0; index -= 1) {
      const rangeBounds = normalizeBounds(selection.ranges[index]);
      const containsBounds =
        bounds.topLeft.row >= rangeBounds.topLeft.row &&
        bounds.bottomRight.row <= rangeBounds.bottomRight.row &&
        bounds.topLeft.col >= rangeBounds.topLeft.col &&
        bounds.bottomRight.col <= rangeBounds.bottomRight.col;
      if (containsBounds) {
        return rangeBounds;
      }
    }

    return normalizeBounds(getSelectionBounds(selection));
  }

  hasBorderInSelection(): boolean {
    const state = this.context.getState();
    const sheet = this.context.engine.getSheet(state.activeSheetId);
    return hasBorderEdgesInBounds(sheet?.borderEdges, getSelectionBounds(state.selection));
  }

  setNextBorderColor(color: string): void {
    this.context.setState({ nextBorderColor: normalizeBorderColor(color) });
  }

  setNextBorderWidth(width: number): void {
    this.context.setState({ nextBorderWidth: normalizeBorderWidth(width) });
  }

  setNextBorderLineStyle(lineStyle: BorderLineStyle): void {
    this.context.setState({ nextBorderLineStyle: normalizeBorderLineStyle(lineStyle) });
  }

  applyBorderPreset(preset: BorderPreset): void {
    const units = this.getSelectedCellUnits();
    if (units.length === 0) return;

    const state = this.context.getState();
    const edgePatches = new Map<
      string,
      {
        key: string;
        owner: ReturnType<typeof getBorderEdgeOwnerForSide>;
        style: BorderStyle | null;
      }
    >();
    const nextStyle = createBorderStyle({
      color: state.nextBorderColor,
      width: state.nextBorderWidth,
      lineStyle: state.nextBorderLineStyle,
    });
    const patchSides = (
      bounds: RectBounds,
      sides: Iterable<BorderSide>,
      style: BorderStyle | null,
    ) => {
      for (const side of sides) {
        for (const edge of getBorderEdgeRefsForSide(side, bounds)) {
          const owner = getBorderEdgeOwnerForSide(side);
          const key = createBorderEdgeKey(edge.axis, edge.line, edge.offset);
          edgePatches.set(`${key}:${owner}`, {
            key,
            owner,
            style: style ? { ...style } : null,
          });
        }
      }
    };

    for (const { bounds } of units) {
      if (preset === "none") {
        patchSides(bounds, ALL_BORDER_SIDES, null);
        continue;
      }

      const sides =
        preset === "all"
          ? ALL_BORDER_SIDES
          : getBorderSidesForPreset(
              preset,
              bounds,
              this.getContainingSelectionBounds(bounds),
            );
      if (sides.length === 0) continue;
      patchSides(bounds, sides, nextStyle);
    }

    if (edgePatches.size === 0) return;

    this.context.withDocumentHistory(() => {
      this.context.engine.patchBorderEdges(
        state.activeSheetId,
        [...edgePatches.values()],
      );
    });
  }

  executeBorderCommand(command: SpreadsheetToolbarBorderCommand): boolean {
    switch (command.kind) {
      case "applyBorderPreset":
        this.applyBorderPreset(command.preset);
        return true;
      case "setNextBorderColor":
        this.setNextBorderColor(command.color);
        return true;
      case "setNextBorderLineStyle":
        this.setNextBorderLineStyle(command.lineStyle);
        return true;
      case "setNextBorderWidth":
        this.setNextBorderWidth(command.width);
        return true;
    }
  }

  dispatchBorderCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarBorderCommand(command)) return false;

    const handled = this.executeBorderCommand(command);
    if (handled) {
      this.context.dismissClipboardOverlay();
    }
    return handled;
  }

  clearSelection(): CellWriteResult {
    const state = this.context.getState();
    if (state.editingCell) return { ok: true };
    const selectedRange = state.selection.ranges.length === 1
      ? state.selection.ranges[0]
      : null;
    const clear = () => this.context.engine.clearCells(
      state.activeSheetId,
      iterateSelection(state.selection),
    );
    const shouldRecord = (writeResult: CellWriteResult) => writeResult.ok;
    const result = selectedRange
      ? this.context.withRangeMutationHistoryResult(
        state.activeSheetId,
        selectedRange,
        getWorkbookRangeMutationEffect("clearContent"),
        clear,
        shouldRecord,
      )
      : this.context.withDocumentHistoryResult(clear, shouldRecord);
    this.publishDataValidationFeedback(result);
    return result;
  }

  clearSelectedAll(): CellWriteResult {
    const state = this.context.getState();
    if (state.editingCell) return { ok: true };
    const selectedRange = state.selection.ranges[0] ?? {
      start: state.selection.activeCell,
      end: state.selection.activeCell,
    };

    const result = this.context.withRangeMutationHistoryResult(
      state.activeSheetId,
      selectedRange,
      getWorkbookRangeMutationEffect("clearAll"),
      () => {
        const sheet = this.context.engine.getSheet(state.activeSheetId);
        const borderPatches = sheet
          ? this.getSelectedCellUnits().flatMap(({ bounds }) => (
              ALL_BORDER_SIDES.flatMap((side) => (
                getBorderEdgeRefsForSide(side, bounds).flatMap((edge) => {
                  const key = createBorderEdgeKey(
                    edge.axis,
                    edge.line,
                    edge.offset,
                  );
                  return sheet.borderEdges[key]
                    ? [{
                        key,
                        owner: getBorderEdgeOwnerForSide(side),
                        style: null,
                      }]
                    : [];
                })
              ))
            ))
          : [];
        const ranges = normalizeConditionalFormatRangesForGrid(
          state.selection.ranges,
          this.context.engine.getState().config,
        );
        return this.context.engine.clearRangeBundle(
          state.activeSheetId,
          iterateSelection(state.selection),
          ranges,
          borderPatches,
        );
      },
      (writeResult) => writeResult.ok,
    );
    this.publishDataValidationFeedback(result);
    return result;
  }

  clearSelectedFormatting(): CellWriteResult {
    const { activeSheetId, selection } = this.context.getState();
    const selectionPreflight = this.context.engine.preflightRangeBundleClear(
      activeSheetId,
      this.getSelectedCellUnits().map(({ anchor }) => anchor),
      [],
    );
    if (!selectionPreflight.ok) {
      this.publishDataValidationFeedback(selectionPreflight);
      return selectionPreflight;
    }
    if (!this.hasSelectedFormattingToClear(activeSheetId)) return { ok: true };
    const selectedRange = selection.ranges[0] ?? {
      start: selection.activeCell,
      end: selection.activeCell,
    };

    const result = this.context.withRangeMutationHistoryResult(
      activeSheetId,
      selectedRange,
      getWorkbookRangeMutationEffect("clearFormatting"),
      () => this.clearSelectedFormattingWithoutHistory(activeSheetId),
      (result) => result.ok,
    );
    this.publishDataValidationFeedback(result);
    return result;
  }

  private hasSelectedFormattingToClear(activeSheetId: string): boolean {
    const sheet = this.context.engine.getSheet(activeSheetId);
    if (!sheet) return false;

    const selectedUnits = this.getSelectedCellUnits();
    const hasCellFormatting = selectedUnits.some(({ anchor }) => {
      const cell = this.context.engine.getCellData(activeSheetId, anchor.row, anchor.col);
      return !!cell?.format;
    });
    const hasBorderFormatting = selectedUnits.some(({ bounds }) =>
      ALL_BORDER_SIDES.some((side) =>
        getBorderEdgeRefsForSide(side, bounds).some((edge) => (
          !!sheet.borderEdges[createBorderEdgeKey(edge.axis, edge.line, edge.offset)]
        )),
      ),
    );
    const conditionalFormatRanges = normalizeConditionalFormatRangesForGrid(
      this.context.getState().selection.ranges,
      this.context.engine.getState().config,
    );
    const hasConditionalFormatting = conditionalFormatRanges.length > 0
      && doConditionalFormatRulesIntersectRanges(
        sheet.conditionalFormats ?? [],
        conditionalFormatRanges,
      );

    return hasCellFormatting || hasBorderFormatting || hasConditionalFormatting;
  }

  private clearSelectedFormattingWithoutHistory(
    activeSheetId: string,
  ): CellWriteResult {
    const sheet = this.context.engine.getSheet(activeSheetId);
    if (!sheet) return { ok: true };
    const before = this.context.engine.createDocumentSnapshot();

    const selectedUnits = this.getSelectedCellUnits();
    const formatPatches = selectedUnits.flatMap(({ anchor }) => {
      const cell = this.context.engine.getCellData(activeSheetId, anchor.row, anchor.col);
      return cell?.format
        ? [{ coord: anchor, format: CLEAR_CELL_FORMAT_PATCH }]
        : [];
    });
    const borderPatches = selectedUnits.flatMap(({ bounds }) =>
      ALL_BORDER_SIDES.flatMap((side) =>
        getBorderEdgeRefsForSide(side, bounds).flatMap((edge) => {
          const key = createBorderEdgeKey(edge.axis, edge.line, edge.offset);
          return sheet.borderEdges[key]
            ? [{
                key,
                owner: getBorderEdgeOwnerForSide(side),
                style: null,
              }]
            : [];
        }),
      ),
    );
    const conditionalFormatRanges = normalizeConditionalFormatRangesForGrid(
      this.context.getState().selection.ranges,
      this.context.engine.getState().config,
    );
    const shouldClearConditionalFormats = conditionalFormatRanges.length > 0
      && doConditionalFormatRulesIntersectRanges(
        sheet.conditionalFormats ?? [],
        conditionalFormatRanges,
      );

    const preflight = this.context.engine.preflightRangeBundleClear(
      activeSheetId,
      selectedUnits.map(({ anchor }) => anchor),
      borderPatches,
    );
    if (!preflight.ok) return preflight;

    if (formatPatches.length > 0) {
      const result = this.context.engine.formatCellPatches(
        activeSheetId,
        formatPatches,
      );
      if (!result.ok) return result;
    }
    if (borderPatches.length > 0) {
      const result = this.context.engine.patchBorderEdges(
        activeSheetId,
        borderPatches,
      );
      if (!result.ok) {
        this.context.engine.replaceDocument(before);
        return result;
      }
    }
    if (shouldClearConditionalFormats) {
      this.context.engine.clearConditionalFormatRulesInRanges(
        activeSheetId,
        conditionalFormatRanges,
      );
    }
    return { ok: true };
  }

  executeClearCommand(command: SpreadsheetToolbarClearCommand): SpreadsheetToolbarCommandResult {
    if (this.context.getState().editingCell) return false;

    switch (command.kind) {
      case "clearAll":
        return this.createClearCommandResult(this.clearSelectedAll());
      case "clearContent":
        return this.createClearCommandResult(this.clearSelection());
      case "clearFormatting":
        return this.createClearCommandResult(this.clearSelectedFormatting());
    }
  }

  dispatchClearCommand(command: unknown): SpreadsheetToolbarCommandResult {
    if (!isSpreadsheetToolbarClearCommand(command)) return false;

    const result = this.executeClearCommand(command);
    const handled = typeof result === "boolean" ? result : result.handled;
    if (handled) {
      this.context.dismissClipboardOverlay();
    }
    return result;
  }

  private createClearCommandResult(
    writeResult: CellWriteResult,
  ): SpreadsheetToolbarCommandResult {
    return writeResult.ok && (writeResult.warnings?.length ?? 0) === 0
      ? true
      : {
          handled: writeResult.ok,
          writeResult,
        };
  }

  private publishDataValidationFeedback(result: CellWriteResult): void {
    if (!result.ok) {
      this.context.setDataValidationFeedback({
        kind: "error",
        message: result.error.message,
        sheetId: result.error.sheetId,
        coord: { row: result.error.coord.row, col: result.error.coord.col },
        ...(result.error.code === "dataValidation" && result.error.messageCode
          ? { messageCode: result.error.messageCode }
          : {}),
        ...(result.error.code === "dataValidation" && result.error.sourceError
          ? { sourceError: result.error.sourceError }
          : {}),
      });
      return;
    }

    const warning = result.warning ?? result.warnings?.[0];
    this.context.setDataValidationFeedback(warning
      ? {
          kind: "warning",
          message: warning.message,
          sheetId: warning.sheetId,
          coord: { row: warning.coord.row, col: warning.coord.col },
          ...(warning.messageCode ? { messageCode: warning.messageCode } : {}),
          ...(warning.sourceError ? { sourceError: warning.sourceError } : {}),
        }
      : null);
  }

  executeCustomColorCommand(command: SpreadsheetCustomColorCommand): boolean {
    switch (command.kind) {
      case "rememberCustomColor":
        this.context.engine.rememberCustomColor(command.color);
        return true;
    }
  }

  dispatchCustomColorCommand(command: unknown): boolean {
    if (!isSpreadsheetCustomColorCommand(command)) return false;

    const handled = this.executeCustomColorCommand(command);
    if (handled) {
      this.context.dismissClipboardOverlay();
    }
    return handled;
  }

  executeFilterCommand(command: SpreadsheetToolbarFilterCommand): boolean {
    return this.context.executeFilterCommand(command);
  }

  dispatchFilterCommand(command: unknown): boolean {
    return this.context.dispatchFilterCommand(command);
  }

  formatSelectedCells(format: Partial<CellFormat>): void {
    const state = this.context.getState();
    this.context.withDocumentHistory(() => {
      this.context.engine.formatCells(
        state.activeSheetId,
        iterateSelection(state.selection),
        format,
      );
    });
  }

  toggleFormat(kind: SpreadsheetToolbarTextStyleKind): void {
    const { activeSheetId, selection } = this.context.getState();
    const cell = this.context.engine.getCellData(
      activeSheetId,
      selection.activeCell.row,
      selection.activeCell.col,
    );
    if (kind === "bold") {
      this.formatSelectedCells({ bold: !cell?.format?.bold });
    } else if (kind === "italic") {
      this.formatSelectedCells({ italic: !cell?.format?.italic });
    } else if (kind === "underline") {
      this.formatSelectedCells({ underline: !cell?.format?.underline });
    } else {
      this.formatSelectedCells({ strikethrough: !cell?.format?.strikethrough });
    }
  }

  executeFormattingCommand(command: SpreadsheetToolbarFormattingCommand): boolean {
    switch (command.kind) {
      case "setDisplayFormat":
        this.formatSelectedCells({ displayFormat: command.displayFormat });
        return true;
      case "setBackgroundColor":
        this.formatSelectedCells({ bgColor: command.color });
        return true;
      case "setFontFamily":
        this.formatSelectedCells({ fontFamily: command.fontFamily });
        return true;
      case "setFontSize":
        this.formatSelectedCells({ fontSize: command.fontSize });
        return true;
      case "setHorizontalAlign":
        this.formatSelectedCells({ align: command.align });
        return true;
      case "setTextColor":
        this.formatSelectedCells({ textColor: command.color });
        return true;
      case "stepDisplayFormatDecimalPlaces": {
        const { activeSheetId, selection } = this.context.getState();
        const activeCell = this.context.engine.getCellData(
          activeSheetId,
          selection.activeCell.row,
          selection.activeCell.col,
        );
        this.formatSelectedCells({
          displayFormat: stepDisplayFormatDecimalPlaces(
            activeCell?.format?.displayFormat,
            command.delta,
          ),
        });
        return true;
      }
      case "setVerticalAlign":
        this.formatSelectedCells({ verticalAlign: command.verticalAlign });
        return true;
      case "setWrapStyle":
        this.formatSelectedCells({ wrapStyle: command.wrapStyle });
        return true;
      case "toggleTextStyle":
        this.toggleFormat(command.style);
        return true;
    }
  }

  dispatchFormattingCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarFormattingCommand(command)) return false;

    const handled = this.executeFormattingCommand(command);
    if (handled) {
      this.context.dismissClipboardOverlay();
    }
    return handled;
  }

  executeFreezePaneCommand(command: SpreadsheetToolbarFreezePaneCommand): boolean {
    if (this.context.getState().editingCell) return false;

    switch (command.kind) {
      case "freezeFirstColumn":
        return this.freezeFirstColumn();
      case "freezePanesAtActiveCell":
        return this.freezePanesAtActiveCell();
      case "freezeTopRow":
        return this.freezeTopRow();
      case "unfreezePanes":
        return this.unfreezePanes();
    }
  }

  dispatchFreezePaneCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarFreezePaneCommand(command)) return false;

    const changed = this.executeFreezePaneCommand(command);
    if (changed) {
      this.context.dismissClipboardOverlay();
    }
    return changed;
  }

  executeGridlinesCommand(command: SpreadsheetToolbarGridlinesCommand): boolean {
    if (this.context.getState().editingCell) return false;
    return this.setWorksheetGridlines(command.showGridlines);
  }

  dispatchGridlinesCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarGridlinesCommand(command)) return false;

    const changed = this.executeGridlinesCommand(command);
    if (changed) {
      this.context.dismissClipboardOverlay();
    }
    return changed;
  }

  setWorksheetGridlines(showGridlines: boolean): boolean {
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.setSheetGridlinesVisibility(
        this.context.getState().activeSheetId,
        showGridlines,
      ),
      (changed) => changed,
    );
  }

  setFreezePanes(frozenRows: number, frozenColumns: number): boolean {
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.setFreezePanes(
        this.context.getState().activeSheetId,
        frozenRows,
        frozenColumns,
      ),
      (changed) => changed,
    );
  }

  freezeTopRow(): boolean {
    return this.setFreezePanes(1, 0);
  }

  freezeFirstColumn(): boolean {
    return this.setFreezePanes(0, 1);
  }

  freezePanesAtActiveCell(): boolean {
    const { activeCell } = this.context.getState().selection;
    return this.setFreezePanes(activeCell.row, activeCell.col);
  }

  unfreezePanes(): boolean {
    return this.setFreezePanes(0, 0);
  }

  executeHistoryClipboardCommand(
    command: SpreadsheetToolbarHistoryClipboardCommand,
  ): SpreadsheetToolbarHistoryClipboardCommandResult {
    const state = this.context.getState();

    switch (command.kind) {
      case "copy":
        if (state.editingCell) return { handled: false };
        this.context.copy();
        return {
          clipboardText: this.context.copySelectionAsTSV(),
          handled: true,
        };
      case "cut":
        if (state.editingCell) return { handled: false };
        this.context.cut();
        return {
          clipboardText: this.context.copySelectionAsTSV(),
          handled: true,
        };
      case "paste":
        if (state.editingCell || !state.clipboard || !state.clipboardMode) {
          return { handled: false };
        }
        {
          const writeResult = this.context.paste();
          return createPasteCommandResult(writeResult);
        }
      case "pasteText":
        if (state.editingCell) return { handled: false };
        {
          const writeResult = this.context.pasteText(command.text);
          return createPasteCommandResult(writeResult);
        }
      case "pasteSpecial":
        if (state.editingCell || !state.clipboard || !state.clipboardMode) {
          return { handled: false };
        }
        {
          const writeResult = this.context.pasteSpecial(
            "options" in command ? command.options : command.mode,
          );
          return createPasteCommandResult(writeResult);
        }
      case "redo":
        this.context.redo();
        return { handled: true };
      case "undo":
        this.context.undo();
        return { handled: true };
    }
  }

  dispatchHistoryClipboardCommand(
    command: unknown,
  ): SpreadsheetToolbarHistoryClipboardCommandResult {
    if (!isSpreadsheetToolbarHistoryClipboardCommand(command)) {
      return { handled: false };
    }

    return this.executeHistoryClipboardCommand(command);
  }

  executeMergeCommand(command: SpreadsheetToolbarMergeCommand): boolean {
    if (this.context.getState().editingCell) return false;

    switch (command.kind) {
      case "mergeSelection":
        return this.mergeSelection(command.mode);
      case "splitSelection":
        return this.splitSelection();
    }
  }

  dispatchMergeCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarMergeCommand(command)) return false;

    const changed = this.executeMergeCommand(command);
    if (changed) {
      this.context.dismissClipboardOverlay();
    }
    return changed;
  }

  mergeSelection(mode: MergeSelectionMode = "all"): boolean {
    const state = this.context.getState();
    if (state.selection.ranges.length !== 1) return false;

    const selectionRange = state.selection.ranges[0];
    const bounds = normalizeBounds(getSelectionBounds(state.selection));
    const preflight = this.context.engine.canMergeRange(state.activeSheetId, bounds, mode);
    if (!preflight.ok || preflight.changed === false) return false;

    this.context.withDocumentHistory(() => {
      this.context.engine.mergeRange(state.activeSheetId, bounds, mode);
    });

    if (mode === "all") {
      this.context.setSelectionFocus(bounds.topLeft);
      this.context.setState({
        selection: this.context.buildSelectionState(bounds.topLeft, bounds.topLeft),
      });
      return true;
    }

    this.context.setSelectionFocus(selectionRange.end);
    this.context.setState({
      selection: this.context.buildSelectionState(selectionRange.start, selectionRange.end),
    });
    return true;
  }

  splitSelection(): boolean {
    const state = this.context.getState();
    if (state.selection.ranges.length !== 1) return false;

    const bounds = normalizeBounds(getSelectionBounds(state.selection));
    if (!this.context.engine.hasMergeInRange(state.activeSheetId, bounds)) return false;

    this.context.withDocumentHistory(() => {
      this.context.engine.splitRange(state.activeSheetId, bounds);
    });

    const latestState = this.context.getState();
    const lastRange = latestState.selection.ranges[latestState.selection.ranges.length - 1];
    this.context.setSelectionFocus(lastRange.end);
    this.context.setState({
      selection: this.context.buildSelectionState(
        latestState.selection.activeCell,
        lastRange.end,
      ),
    });
    return true;
  }

  executeSettingsCommand(command: SpreadsheetToolbarSettingsCommand): boolean {
    switch (command.kind) {
      case "setToolbarSettings":
        this.context.engine.setSettings(command.settings);
        return true;
    }
  }

  dispatchSettingsCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarSettingsCommand(command)) return false;

    const handled = this.executeSettingsCommand(command);
    if (handled) {
      this.context.dismissClipboardOverlay();
    }
    return handled;
  }

  executeTableCommand(command: SpreadsheetToolbarTableCommand): boolean {
    return this.context.executeTableCommand(command);
  }

  dispatchTableCommand(command: unknown): boolean {
    return this.context.dispatchTableCommand(command);
  }
}

function isSpreadsheetToolbarSettingsCommand(
  command: unknown,
): command is SpreadsheetToolbarSettingsCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }
  if (command.kind !== "setToolbarSettings" || !("settings" in command)) {
    return false;
  }

  return isPartialSpreadsheetToolbarSettings(command.settings);
}

function isPartialSpreadsheetToolbarSettings(
  settings: unknown,
): settings is Partial<SpreadsheetToolbarSettings> {
  if (!settings || typeof settings !== "object") return false;

  const allowedKeys = new Set([
    "currencySymbol",
    "dateOrderPreference",
    "decimalSeparator",
    "functionLanguage",
    "locale",
    "thousandsSeparator",
  ]);
  const keys = Object.keys(settings);
  if (keys.length === 0) return false;
  if (keys.some((key) => !allowedKeys.has(key))) return false;

  if ("currencySymbol" in settings && typeof settings.currencySymbol !== "string") {
    return false;
  }
  if ("dateOrderPreference" in settings && !isDateOrderPreference(settings.dateOrderPreference)) {
    return false;
  }
  if ("decimalSeparator" in settings && typeof settings.decimalSeparator !== "string") {
    return false;
  }
  if ("functionLanguage" in settings && !isFunctionLanguageSetting(settings.functionLanguage)) {
    return false;
  }
  if ("locale" in settings && typeof settings.locale !== "string") {
    return false;
  }
  if ("thousandsSeparator" in settings && typeof settings.thousandsSeparator !== "string") {
    return false;
  }

  return true;
}

function isSpreadsheetToolbarHistoryClipboardCommand(
  command: unknown,
): command is SpreadsheetToolbarHistoryClipboardCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (
    command.kind === "copy"
    || command.kind === "cut"
    || command.kind === "paste"
    || command.kind === "redo"
    || command.kind === "undo"
  ) {
    return true;
  }
  if (command.kind === "pasteText" && "text" in command) {
    return typeof command.text === "string";
  }
  if (command.kind === "pasteSpecial" && "mode" in command) {
    return isSpreadsheetPasteSpecialMode(command.mode);
  }
  if (command.kind === "pasteSpecial" && "options" in command) {
    return isSpreadsheetPasteSpecialOptions(command.options);
  }

  return false;
}

function isSpreadsheetToolbarClearCommand(
  command: unknown,
): command is SpreadsheetToolbarClearCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "clearAll"
    || command.kind === "clearContent"
    || command.kind === "clearFormatting";
}

function isSpreadsheetToolbarBorderCommand(
  command: unknown,
): command is SpreadsheetToolbarBorderCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "applyBorderPreset" && "preset" in command) {
    return command.preset === "all"
      || command.preset === "inner"
      || command.preset === "horizontal"
      || command.preset === "vertical"
      || command.preset === "outer"
      || command.preset === "left"
      || command.preset === "right"
      || command.preset === "top"
      || command.preset === "bottom"
      || command.preset === "none";
  }
  if (command.kind === "setNextBorderColor" && "color" in command) {
    return typeof command.color === "string";
  }
  if (command.kind === "setNextBorderLineStyle" && "lineStyle" in command) {
    return command.lineStyle === "solid"
      || command.lineStyle === "dashed"
      || command.lineStyle === "dotted"
      || command.lineStyle === "double";
  }
  if (command.kind === "setNextBorderWidth" && "width" in command) {
    return typeof command.width === "number" && Number.isFinite(command.width);
  }

  return false;
}

function isSpreadsheetToolbarFormattingCommand(
  command: unknown,
): command is SpreadsheetToolbarFormattingCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "setDisplayFormat" && "displayFormat" in command) {
    return command.displayFormat === undefined || typeof command.displayFormat === "string";
  }
  if (command.kind === "setBackgroundColor" && "color" in command) {
    return command.color === undefined || typeof command.color === "string";
  }
  if (command.kind === "setFontFamily" && "fontFamily" in command) {
    return command.fontFamily === undefined || typeof command.fontFamily === "string";
  }
  if (command.kind === "setFontSize" && "fontSize" in command) {
    return command.fontSize === undefined || typeof command.fontSize === "number";
  }
  if (command.kind === "setHorizontalAlign" && "align" in command) {
    return command.align === "left"
      || command.align === "center"
      || command.align === "right";
  }
  if (command.kind === "setTextColor" && "color" in command) {
    return command.color === undefined || typeof command.color === "string";
  }
  if (command.kind === "stepDisplayFormatDecimalPlaces" && "delta" in command) {
    return command.delta === -1 || command.delta === 1;
  }
  if (command.kind === "setVerticalAlign" && "verticalAlign" in command) {
    return command.verticalAlign === "top"
      || command.verticalAlign === "middle"
      || command.verticalAlign === "bottom";
  }
  if (command.kind === "setWrapStyle" && "wrapStyle" in command) {
    return command.wrapStyle === "overflow"
      || command.wrapStyle === "wrap"
      || command.wrapStyle === "clip";
  }
  if (command.kind === "toggleTextStyle" && "style" in command) {
    return command.style === "bold"
      || command.style === "italic"
      || command.style === "strikethrough"
      || command.style === "underline";
  }

  return false;
}

function isSpreadsheetToolbarMergeCommand(
  command: unknown,
): command is SpreadsheetToolbarMergeCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "splitSelection") return true;
  if (command.kind !== "mergeSelection" || !("mode" in command)) return false;

  return command.mode === "all"
    || command.mode === "horizontal"
    || command.mode === "vertical";
}

function isSpreadsheetToolbarFreezePaneCommand(
  command: unknown,
): command is SpreadsheetToolbarFreezePaneCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "freezeFirstColumn"
    || command.kind === "freezePanesAtActiveCell"
    || command.kind === "freezeTopRow"
    || command.kind === "unfreezePanes";
}

function isSpreadsheetToolbarGridlinesCommand(
  command: unknown,
): command is SpreadsheetToolbarGridlinesCommand {
  return Boolean(
    command
    && typeof command === "object"
    && "kind" in command
    && command.kind === "setWorksheetGridlines"
    && "showGridlines" in command
    && typeof command.showGridlines === "boolean",
  );
}

function isDateOrderPreference(value: unknown): value is SpreadsheetToolbarSettings["dateOrderPreference"] {
  return value === "browser"
    || value === "dmy"
    || value === "mdy"
    || value === "ymd";
}

function isFunctionLanguageSetting(value: unknown): value is SpreadsheetToolbarSettings["functionLanguage"] {
  return value === ""
    || value === "en"
    || value === "fr";
}

function isSpreadsheetCustomColorCommand(
  command: unknown,
): command is SpreadsheetCustomColorCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "rememberCustomColor"
    && "color" in command
    && typeof command.color === "string";
}
