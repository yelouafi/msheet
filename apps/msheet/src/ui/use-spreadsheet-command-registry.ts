import { useMemo } from "react";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import { stepSpreadsheetZoom } from "./spreadsheet-zoom";
import type { DelimitedTextFileCommands } from "./use-delimited-text-file-commands";
import type { NativeWorkbookFileCommands } from "./use-native-workbook-file-commands";
import {
  getSpreadsheetSemanticCommandId,
  type SpreadsheetSemanticCommand,
} from "./spreadsheet-command-ids";
import {
  useSpreadsheetToolbarCommandRegistry,
  type SpreadsheetToolbarCommandRegistry,
} from "./use-spreadsheet-toolbar-command-registry";
import type {
  SpreadsheetPrintAreaReadModel,
  SpreadsheetPrintCommand,
  SpreadsheetPrintHeaderFooterReadModel,
  SpreadsheetPrintPageBreakReadModel,
  SpreadsheetPrintRepeatTitlesReadModel,
  SpreadsheetFormulaSuggestionCommand,
  SpreadsheetFormulaSuggestionsReadModel,
  SpreadsheetFillReadModel,
  SpreadsheetFillSelectionCommand,
  SpreadsheetCellShiftReadModel,
  SpreadsheetStructuralCommand,
  SpreadsheetRemoveDuplicatesReadModel,
  SpreadsheetTextToColumnsReadModel,
  SpreadsheetTrimWhitespaceReadModel,
  SpreadsheetToolbarCommand,
  SpreadsheetHyperlinkAuthoringReadModel,
} from "./spreadsheet-ui-session";
import { getDisplayFormatMenuSections } from "./spreadsheet-ui-session";
import type {
  GridContextMenuCommandItem,
  GridContextMenuCommandItemKind,
  GridContextMenuModel,
} from "./grid-context-menu-types";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { setShowFormulaBar } from "./formula-bar-visibility-model";
import { useFormulaBarVisibility } from "./use-formula-bar-visibility";
import { setShowHeadings } from "./worksheet-headings-visibility-model";
import { useWorksheetHeadingsVisibility } from "./use-worksheet-headings-visibility";
import { setShowFormulas } from "./show-formulas-model";
import { useShowFormulas } from "./use-show-formulas";
import {
  setWorksheetViewMode,
  type WorksheetViewMode,
} from "./worksheet-view-mode-model";
import { useWorksheetViewMode } from "./use-worksheet-view-mode";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useFocusedExternalModel } from "./use-focused-external-model";
import type { GridSplitPanePreference } from "./spreadsheet-ui-renderer";

export type SpreadsheetCommandCategory =
  | "data"
  | "edit"
  | "file"
  | "format"
  | "insert"
  | "tools"
  | "view";

export interface SpreadsheetCommandShortcut {
  alt?: boolean;
  code?: string;
  key: string;
  primary?: boolean;
  shift?: boolean;
}

export interface SpreadsheetCommandRegistryItem {
  category: SpreadsheetCommandCategory;
  categoryLabel: string;
  checked?: boolean;
  descriptor?: SpreadsheetSemanticCommand;
  enabled: boolean;
  globalShortcuts?: readonly SpreadsheetCommandShortcut[];
  id: string;
  keywords?: string;
  label: string;
  menuGroup: number;
  menuVisible?: boolean;
  radioGroup?: string;
  run: () => void;
  shortcut?: string;
}

interface UseSpreadsheetCommandRegistryOptions {
  conditionalFormatPanelOpen: boolean;
  delimitedText: DelimitedTextFileCommands;
  nativeWorkbook: NativeWorkbookFileCommands;
  onCreateTable: () => void;
  onOpenDataValidation: () => void;
  onOpenDeleteCells: () => void;
  onFind: () => void;
  onGoTo: () => void;
  onInsertChart: () => void;
  onInsertPivotTable: () => void;
  onOpenFillSeries: () => void;
  onOpenInsertCells: () => void;
  onOpenHyperlink: () => void;
  onOpenNamedRangeManager: () => void;
  onOpenPasteSpecial: () => void;
  onOpenRemoveDuplicates: () => void;
  onOpenTextToColumns: () => void;
  onOpenCommandFinder: () => void;
  onPrint: () => void;
  onOpenSettings: () => void;
  onReplace: () => void;
  onSplitPaneChange: (preference: GridSplitPanePreference) => void;
  onToggleConditionalFormatPanel: () => void;
  splitPane: GridSplitPanePreference;
  onZoomChange: (zoom: number) => void;
  zoom: number;
}

export interface SpreadsheetCommandRegistry {
  commands: readonly SpreadsheetCommandRegistryItem[];
  settings: SpreadsheetToolbarCommandRegistry["settings"];
  toolbar: SpreadsheetToolbarCommandRegistry;
}

const FREEZE_LABEL_KEYS = {
  "freeze-first-column": "toolbar.freezeFirstColumn",
  "freeze-panes": "toolbar.freezePanes",
  "freeze-top-row": "toolbar.freezeTopRow",
  unfreeze: "toolbar.unfreezePanes",
} as const satisfies Record<string, UiMessageKey>;

const APP_MENU_FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72] as const;

function findGridContextMenuCommand(
  model: GridContextMenuModel,
  kind: GridContextMenuCommandItemKind,
): GridContextMenuCommandItem | null {
  for (const section of model.sections) {
    const item = section.items.find((candidate): candidate is GridContextMenuCommandItem => (
      candidate.kind === kind && "command" in candidate
    ));
    if (item) return item;
  }
  return null;
}

function matchesModifier(actual: boolean, expected: boolean | undefined): boolean {
  return actual === (expected ?? false);
}

function getSpreadsheetPrintAreaReadModel(): SpreadsheetPrintAreaReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.printing.getPrintAreaReadModel();
}

function getSpreadsheetPageBreakReadModel(): SpreadsheetPrintPageBreakReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.printing.getPageBreakReadModel();
}

function getSpreadsheetRepeatTitlesReadModel(): SpreadsheetPrintRepeatTitlesReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.printing.getRepeatTitlesReadModel();
}

function getSpreadsheetHeaderFooterReadModel(): SpreadsheetPrintHeaderFooterReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.printing.getHeaderFooterReadModel();
}

function getSpreadsheetFormulaSuggestionsReadModel(): SpreadsheetFormulaSuggestionsReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.formulaSuggestions.getReadModel();
}

function getSpreadsheetFillReadModel(): SpreadsheetFillReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.fill.getReadModel();
}

function getSpreadsheetCellShiftReadModel(): SpreadsheetCellShiftReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.structural.getCellShiftReadModel();
}

function getInsertCellsDialogEnabled(): boolean {
  return getSpreadsheetSessionRuntimeBinding()
    .session.structural.getInsertCellsDialogReadModel().enabled;
}

function getDeleteCellsDialogEnabled(): boolean {
  return getSpreadsheetSessionRuntimeBinding()
    .session.structural.getDeleteCellsDialogReadModel().enabled;
}

function getPasteSpecialDialogEnabled(): boolean {
  return getSpreadsheetSessionRuntimeBinding()
    .session.clipboard.getPasteSpecialDialogReadModel().enabled;
}

function getTextToColumnsReadModel(): SpreadsheetTextToColumnsReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.textToColumns.getReadModel();
}

function getRemoveDuplicatesReadModel(): SpreadsheetRemoveDuplicatesReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.removeDuplicates.getReadModel();
}

function getTrimWhitespaceReadModel(): SpreadsheetTrimWhitespaceReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.trimWhitespace.getReadModel();
}

function getHyperlinkAuthoringReadModel(): SpreadsheetHyperlinkAuthoringReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.hyperlinks.getAuthoringReadModel();
}

export function restoreWorksheetViewFocus(returnFocusToGrid: () => void): void {
  const { interaction, session } = getSpreadsheetSessionRuntimeBinding();
  const state = session.getState();
  if (!state.editingCell) {
    returnFocusToGrid();
    return;
  }

  interaction.focusEditor(state.editorSelectionStart, state.editorSelectionEnd);
  queueMicrotask(() => requestAnimationFrame(() => {
    const editor = document.querySelector<HTMLTextAreaElement>('textarea[aria-label="Cell editor"]');
    editor?.focus();
    editor?.setSelectionRange(state.editorSelectionStart, state.editorSelectionEnd);
  }));
}

export function matchesSpreadsheetCommandShortcut(
  command: SpreadsheetCommandRegistryItem,
  event: KeyboardEvent,
): boolean {
  return command.globalShortcuts?.some((shortcut) => (
    (
      event.key.toLowerCase() === shortcut.key.toLowerCase()
      || (shortcut.code !== undefined && event.code === shortcut.code)
    )
    && matchesModifier(event.altKey, shortcut.alt)
    && matchesModifier(event.shiftKey, shortcut.shift)
    && (shortcut.primary
      ? (event.ctrlKey || event.metaKey)
      : (!event.ctrlKey && !event.metaKey))
  )) ?? false;
}

export function getSpreadsheetCommand(
  commands: readonly SpreadsheetCommandRegistryItem[],
  id: string,
): SpreadsheetCommandRegistryItem | undefined {
  return commands.find((command) => command.id === id);
}

export function useSpreadsheetCommandRegistry({
  conditionalFormatPanelOpen,
  delimitedText,
  nativeWorkbook,
  onCreateTable,
  onOpenDataValidation,
  onOpenDeleteCells,
  onFind,
  onGoTo,
  onInsertChart,
  onInsertPivotTable,
  onOpenFillSeries,
  onOpenInsertCells,
  onOpenHyperlink,
  onOpenNamedRangeManager,
  onOpenPasteSpecial,
  onOpenRemoveDuplicates,
  onOpenTextToColumns,
  onOpenCommandFinder,
  onPrint,
  onOpenSettings,
  onReplace,
  onSplitPaneChange,
  onToggleConditionalFormatPanel,
  splitPane,
  onZoomChange,
  zoom,
}: UseSpreadsheetCommandRegistryOptions): SpreadsheetCommandRegistry {
  const { t } = useUiStrings();
  const showFormulaBar = useFormulaBarVisibility();
  const showFormulas = useShowFormulas();
  const showHeadings = useWorksheetHeadingsVisibility();
  const worksheetViewMode = useWorksheetViewMode();
  const returnFocusToGrid = useGridFocusReturn();
  const toolbar = useSpreadsheetToolbarCommandRegistry();
  const gridContextMenu = getSpreadsheetSessionRuntimeBinding().session.gridContextMenu.getModel("cell");
  const printArea = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSpreadsheetPrintAreaReadModel,
  );
  const pageBreaks = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSpreadsheetPageBreakReadModel,
  );
  const repeatTitles = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSpreadsheetRepeatTitlesReadModel,
  );
  const headerFooter = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSpreadsheetHeaderFooterReadModel,
  );
  const formulaSuggestions = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSpreadsheetFormulaSuggestionsReadModel,
  );
  const fill = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSpreadsheetFillReadModel,
  );
  const cellShifts = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSpreadsheetCellShiftReadModel,
  );
  const hyperlink = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getHyperlinkAuthoringReadModel,
  );
  const insertCellsDialogEnabled = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getInsertCellsDialogEnabled,
  );
  const deleteCellsDialogEnabled = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getDeleteCellsDialogEnabled,
  );
  const pasteSpecialDialogEnabled = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getPasteSpecialDialogEnabled,
  );
  const textToColumns = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getTextToColumnsReadModel,
  );
  const removeDuplicates = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getRemoveDuplicatesReadModel,
  );
  const trimWhitespace = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getTrimWhitespaceReadModel,
  );
  const historyClipboard = toolbar.historyClipboard;
  const formatting = toolbar.formatting;
  const toolbarActions = toolbar.actions;
  const settings = toolbar.settings;

  const commands = useMemo<SpreadsheetCommandRegistryItem[]>(() => {
    const formattingModel = {
      ...formatting.viewModel.formatting,
      ...formatting.actions.formatting,
    };
    const textStyles = new Map(
      formattingModel.textStyles.map((option) => [option.style, option]),
    );
    const horizontalAligns = new Map(
      formattingModel.horizontalAligns.map((option) => [option.align, option]),
    );
    const displayFormatOptions = getDisplayFormatMenuSections({
      currencySymbol: formattingModel.resolvedCurrencySymbol,
      locale: formattingModel.locale,
      dateOrderPreference: formattingModel.dateOrderPreference,
      includeCustom: false,
    }).flat();
    const clear = {
      ...toolbarActions.viewModel.clear,
      ...toolbarActions.actions.clear,
    };
    const filter = {
      ...toolbarActions.viewModel.filter,
      ...toolbarActions.actions.filter,
    };
    const freeze = {
      ...toolbarActions.viewModel.freeze,
      ...toolbarActions.actions.freeze,
    };
    const gridlines = {
      ...toolbarActions.viewModel.gridlines,
      ...toolbarActions.actions.gridlines,
    };
    const merge = {
      ...toolbarActions.viewModel.merge,
      ...toolbarActions.actions.merge,
    };
    const categoryLabels: Record<SpreadsheetCommandCategory, string> = {
      data: t("menu.data"),
      edit: t("menu.edit"),
      file: t("menu.file"),
      format: t("menu.format"),
      insert: t("menu.insert"),
      tools: t("commandFinder.category.tools"),
      view: t("menu.view"),
    };
    const viewModes: Array<{
      id: string;
      label: UiMessageKey;
      mode: WorksheetViewMode;
    }> = [
      { id: "view-normal", label: "view.normal", mode: "normal" },
      { id: "view-page-layout", label: "view.pageLayout", mode: "page-layout" },
      {
        id: "view-page-break-preview",
        label: "view.pageBreakPreview",
        mode: "page-break-preview",
      },
    ];
    const gridStructuralCommands = {
      deleteColumns: findGridContextMenuCommand(gridContextMenu, "deleteColumns"),
      deleteRows: findGridContextMenuCommand(gridContextMenu, "deleteRows"),
      insertColumnsLeft: findGridContextMenuCommand(gridContextMenu, "insertColumnsLeft"),
      insertColumnsRight: findGridContextMenuCommand(gridContextMenu, "insertColumnsRight"),
      insertRowsAbove: findGridContextMenuCommand(gridContextMenu, "insertRowsAbove"),
      insertRowsBelow: findGridContextMenuCommand(gridContextMenu, "insertRowsBelow"),
    };
    const runGridContextCommand = (item: GridContextMenuCommandItem | null) => {
      if (!item?.enabled) return;
      if (gridContextMenu.dispatchCommand(item.command)) returnFocusToGrid();
    };
    const historyCommands = {
      copy: { kind: "copy" },
      cut: { kind: "cut" },
      paste: { kind: "paste" },
      redo: { kind: "redo" },
      undo: { kind: "undo" },
    } as const;
    const formatPainterCommand = { kind: "captureFormatPainter" } as const;
    const runToolbarCommand = (descriptor: SpreadsheetToolbarCommand) => {
      toolbar.dispatchCommand(descriptor);
    };
    const runPrintCommand = (descriptor: SpreadsheetPrintCommand) => {
      if (getSpreadsheetSessionRuntimeBinding().session.printing.dispatch(descriptor)) {
        returnFocusToGrid();
      }
    };
    const runFormulaSuggestionCommand = (descriptor: SpreadsheetFormulaSuggestionCommand) => {
      getSpreadsheetSessionRuntimeBinding().interaction.startFormulaSuggestion(
        descriptor.function,
      );
    };
    const runFillCommand = (descriptor: SpreadsheetFillSelectionCommand) => {
      if (getSpreadsheetSessionRuntimeBinding().session.fill.execute(descriptor)) {
        returnFocusToGrid();
      }
    };
    const runCellShiftCommand = (descriptor: Extract<
      SpreadsheetStructuralCommand,
      { kind: "deleteCells" | "insertCells" }
    >) => {
      if (getSpreadsheetSessionRuntimeBinding().session.structural.execute(descriptor)) {
        returnFocusToGrid();
      }
    };
    const fillLabelKeys = {
      down: "fill.down",
      up: "fill.up",
      left: "fill.left",
      right: "fill.right",
    } as const satisfies Record<SpreadsheetFillSelectionCommand["direction"], UiMessageKey>;
    const formulaSuggestionLabelKeys = {
      sum: "formulaSuggestions.autoSum",
      average: "formulaSuggestions.average",
      count: "formulaSuggestions.count",
      min: "formulaSuggestions.min",
      max: "formulaSuggestions.max",
    } as const satisfies Record<
      SpreadsheetFormulaSuggestionCommand["function"],
      UiMessageKey
    >;
    const styleCommand = (
      id: "bold" | "italic" | "strikethrough" | "underline",
      label: string,
      shortcut?: string,
    ): SpreadsheetCommandRegistryItem => {
      const option = textStyles.get(id);
      const descriptor = option?.command;
      return {
        category: "format",
        categoryLabel: categoryLabels.format,
        checked: option?.active ?? false,
        enabled: option?.enabled ?? false,
        ...(descriptor ? { descriptor } : {}),
        id: descriptor ? getSpreadsheetSemanticCommandId(descriptor) : `format-${id}`,
        label: label.replace(/\s+\([^)]*\)$/, ""),
        menuGroup: 0,
        run: () => descriptor ? toolbar.dispatchCommand(descriptor) : undefined,
        shortcut,
      };
    };
    const alignCommand = (
      id: "center" | "left" | "right",
      label: string,
    ): SpreadsheetCommandRegistryItem => {
      const option = horizontalAligns.get(id);
      const descriptor = option?.command;
      return {
        category: "format",
        categoryLabel: categoryLabels.format,
        checked: option?.active ?? false,
        enabled: option?.enabled ?? false,
        ...(descriptor ? { descriptor } : {}),
        id: descriptor ? getSpreadsheetSemanticCommandId(descriptor) : `align-${id}`,
        label,
        menuGroup: 1,
        run: () => descriptor ? toolbar.dispatchCommand(descriptor) : undefined,
      };
    };

    return [
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        globalShortcuts: [{ key: "n", primary: true }],
        id: "file-new-workbook",
        keywords: "new blank document",
        label: t("file.newWorkbook"),
        menuGroup: 0,
        run: nativeWorkbook.createNewWorkbook,
        shortcut: "Ctrl+N",
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        globalShortcuts: [{ key: "o", primary: true }],
        id: "file-open-workbook",
        keywords: "open load file",
        label: t("file.openWorkbook"),
        menuGroup: 0,
        run: nativeWorkbook.openFilePicker,
        shortcut: "Ctrl+O",
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        globalShortcuts: [{ key: "s", primary: true, shift: true }],
        id: "file-save-copy",
        keywords: "download save native msheet",
        label: t("file.saveCopy"),
        menuGroup: 1,
        run: nativeWorkbook.saveCopy,
        shortcut: "Ctrl+Shift+S",
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "file-download-xlsx",
        keywords: "download export excel xlsx",
        label: t("file.downloadXlsx"),
        menuGroup: 1,
        run: nativeWorkbook.exportXlsx,
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "file-import-delimited",
        keywords: "open csv tsv",
        label: t("toolbar.importDelimitedText"),
        menuGroup: 2,
        run: delimitedText.openFilePicker,
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "file-export-csv",
        keywords: "download save",
        label: t("toolbar.exportCsv"),
        menuGroup: 3,
        run: () => delimitedText.exportFile("csv"),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "file-export-tsv",
        keywords: "download save",
        label: t("toolbar.exportTsv"),
        menuGroup: 3,
        run: () => delimitedText.exportFile("tsv"),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        descriptor: printArea.setFromSelection.command,
        enabled: printArea.setFromSelection.enabled && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(printArea.setFromSelection.command),
        keywords: "set define selected cells page setup",
        label: t("print.area.set"),
        menuGroup: 4,
        run: () => runPrintCommand(printArea.setFromSelection.command),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        descriptor: printArea.clear.command,
        enabled: printArea.clear.enabled && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(printArea.clear.command),
        keywords: "clear remove page setup",
        label: t("print.area.clear"),
        menuGroup: 4,
        run: () => runPrintCommand(printArea.clear.command),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        descriptor: pageBreaks.insertRowAtActiveCell.command,
        enabled: pageBreaks.insertRowAtActiveCell.enabled
          && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(pageBreaks.insertRowAtActiveCell.command),
        keywords: "insert manual row page break print",
        label: t("print.breaks.insertRow"),
        menuGroup: 5,
        run: () => runPrintCommand(pageBreaks.insertRowAtActiveCell.command),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        descriptor: pageBreaks.insertColumnAtActiveCell.command,
        enabled: pageBreaks.insertColumnAtActiveCell.enabled
          && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(pageBreaks.insertColumnAtActiveCell.command),
        keywords: "insert manual column page break print",
        label: t("print.breaks.insertColumn"),
        menuGroup: 5,
        run: () => runPrintCommand(pageBreaks.insertColumnAtActiveCell.command),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        descriptor: pageBreaks.clearAll.command,
        enabled: pageBreaks.clearAll.enabled && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(pageBreaks.clearAll.command),
        keywords: "clear remove manual page breaks print",
        label: t("print.breaks.clear"),
        menuGroup: 5,
        run: () => runPrintCommand(pageBreaks.clearAll.command),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        descriptor: repeatTitles.rows.setFromSelection.command,
        enabled: repeatTitles.rows.setFromSelection.enabled
          && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(repeatTitles.rows.setFromSelection.command),
        keywords: "repeat selected title rows print every page",
        label: t("print.titles.setRows"),
        menuGroup: 6,
        run: () => runPrintCommand(repeatTitles.rows.setFromSelection.command),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        descriptor: repeatTitles.columns.setFromSelection.command,
        enabled: repeatTitles.columns.setFromSelection.enabled
          && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(repeatTitles.columns.setFromSelection.command),
        keywords: "repeat selected title columns print every page",
        label: t("print.titles.setColumns"),
        menuGroup: 6,
        run: () => runPrintCommand(repeatTitles.columns.setFromSelection.command),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        descriptor: repeatTitles.clearAll.command,
        enabled: repeatTitles.clearAll.enabled && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(repeatTitles.clearAll.command),
        keywords: "clear remove repeating print titles",
        label: t("print.titles.clear"),
        menuGroup: 6,
        run: () => runPrintCommand(repeatTitles.clearAll.command),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        descriptor: headerFooter.clearAll.command,
        enabled: headerFooter.clearAll.enabled && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(headerFooter.clearAll.command),
        keywords: "clear remove print headers footers page fields",
        label: t("print.headerFooter.clear"),
        menuGroup: 7,
        run: () => runPrintCommand(headerFooter.clearAll.command),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        globalShortcuts: [{ key: "p", primary: true }],
        id: "print",
        label: t("print.command"),
        menuGroup: 8,
        run: onPrint,
        shortcut: "Ctrl+P",
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: true,
        id: "settings",
        label: t("toolbar.settings"),
        menuGroup: 9,
        run: onOpenSettings,
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        descriptor: historyCommands.undo,
        enabled: true,
        id: getSpreadsheetSemanticCommandId(historyCommands.undo),
        label: t("toolbar.undo"),
        menuGroup: 0,
        run: () => runToolbarCommand(historyCommands.undo),
        shortcut: "Ctrl+Z",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        descriptor: historyCommands.redo,
        enabled: true,
        id: getSpreadsheetSemanticCommandId(historyCommands.redo),
        label: t("toolbar.redo"),
        menuGroup: 0,
        run: () => runToolbarCommand(historyCommands.redo),
        shortcut: "Ctrl+Shift+Z",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        descriptor: historyCommands.cut,
        enabled: !historyClipboard.isEditing,
        id: getSpreadsheetSemanticCommandId(historyCommands.cut),
        label: t("toolbar.cut"),
        menuGroup: 1,
        run: () => runToolbarCommand(historyCommands.cut),
        shortcut: "Ctrl+X",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        descriptor: historyCommands.copy,
        enabled: !historyClipboard.isEditing,
        id: getSpreadsheetSemanticCommandId(historyCommands.copy),
        label: t("toolbar.copy"),
        menuGroup: 1,
        run: () => runToolbarCommand(historyCommands.copy),
        shortcut: "Ctrl+C",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        descriptor: historyCommands.paste,
        enabled: !historyClipboard.isEditing,
        id: getSpreadsheetSemanticCommandId(historyCommands.paste),
        label: t("toolbar.paste"),
        menuGroup: 1,
        run: () => runToolbarCommand(historyCommands.paste),
        shortcut: "Ctrl+V",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: pasteSpecialDialogEnabled,
        id: "paste-special",
        keywords: "values formulas formatting validation transpose skip blanks add subtract multiply divide",
        label: t("pasteSpecial.title"),
        menuGroup: 1,
        run: onOpenPasteSpecial,
      },
      ...(["values", "formats", "formula", "validation", "column-width"] as const).map((mode) => {
        const descriptor = { kind: "pasteSpecial" as const, mode };
        const label = mode === "values"
          ? t("toolbar.pasteSpecial.values")
          : mode === "formats"
            ? t("toolbar.pasteSpecial.formats")
            : mode === "formula"
              ? t("toolbar.pasteSpecial.formulas")
              : mode === "validation"
                ? t("toolbar.pasteSpecial.validation")
                : t("toolbar.pasteSpecial.columnWidths");
        return {
          category: "edit" as const,
          categoryLabel: categoryLabels.edit,
          descriptor,
          enabled: historyClipboard.hasClipboard && !historyClipboard.isEditing,
          id: getSpreadsheetSemanticCommandId(descriptor),
          label,
          menuGroup: 1,
          menuVisible: false,
          run: () => runToolbarCommand(descriptor),
        };
      }),
      {
        category: "format",
        categoryLabel: categoryLabels.format,
        checked: historyClipboard.formatPainterActive,
        descriptor: formatPainterCommand,
        enabled: historyClipboard.canFormatPaint,
        id: getSpreadsheetSemanticCommandId(formatPainterCommand),
        keywords: "copy formatting paint styles number format borders conditional formatting",
        label: t("toolbar.formatPainter"),
        menuGroup: 0,
        menuVisible: false,
        run: () => {
          const { interaction } = getSpreadsheetSessionRuntimeBinding();
          if (interaction.startFormatPainting()) returnFocusToGrid();
        },
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: !toolbarActions.viewModel.isEditing,
        globalShortcuts: [{ key: "f", primary: true }],
        id: "find",
        keywords: "search",
        label: t("find.title"),
        menuGroup: 2,
        run: onFind,
        shortcut: "Ctrl+F",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: !toolbarActions.viewModel.isEditing,
        globalShortcuts: [{ key: "h", primary: true }],
        id: "replace",
        label: t("find.replaceTitle"),
        menuGroup: 2,
        run: onReplace,
        shortcut: "Ctrl+H",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: !toolbarActions.viewModel.isEditing,
        globalShortcuts: [{ key: "F5" }, { key: "g", primary: true }],
        id: "go-to",
        keywords: "cell reference name",
        label: t("goTo.title"),
        menuGroup: 2,
        run: onGoTo,
        shortcut: "Ctrl+G",
      },
      ...fill.directions.map((option) => ({
        category: "edit" as const,
        categoryLabel: categoryLabels.edit,
        descriptor: option.command,
        enabled: option.enabled,
        id: getSpreadsheetSemanticCommandId(option.command),
        keywords: `copy source edge autofill ${option.direction}`,
        label: t(fillLabelKeys[option.direction]),
        menuGroup: 3,
        run: () => runFillCommand(option.command),
        shortcut: option.direction === "down"
          ? "Ctrl+D"
          : option.direction === "right"
            ? "Ctrl+R"
            : undefined,
      })),
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: fill.fillSeriesEnabled,
        id: "fill-series",
        keywords: "series numbers dates weekdays months text pattern step stop",
        label: t("fill.series"),
        menuGroup: 3,
        run: onOpenFillSeries,
      },
      {
        category: "insert",
        categoryLabel: categoryLabels.insert,
        enabled: insertCellsDialogEnabled,
        id: "insert-cells",
        keywords: "blank cells shift down right",
        label: t("cellShift.insertCells"),
        menuGroup: 4,
        run: onOpenInsertCells,
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: deleteCellsDialogEnabled,
        id: "delete-cells",
        keywords: "remove cells shift up left",
        label: t("cellShift.deleteCells"),
        menuGroup: 4,
        run: onOpenDeleteCells,
      },
      ...[
        ...cellShifts.insertOptions,
        ...cellShifts.deleteOptions,
      ].map((option) => ({
        category: option.command.kind === "insertCells" ? "insert" as const : "edit" as const,
        categoryLabel: option.command.kind === "insertCells"
          ? categoryLabels.insert
          : categoryLabels.edit,
        descriptor: option.command,
        enabled: option.enabled,
        id: getSpreadsheetSemanticCommandId(option.command),
        keywords: "cells structure move blank",
        label: option.command.kind === "insertCells"
          ? option.shift === "down"
            ? t("cellShift.insertDown")
            : t("cellShift.insertRight")
          : option.shift === "up"
            ? t("cellShift.deleteUp")
            : t("cellShift.deleteLeft"),
        menuGroup: 4,
        menuVisible: false,
        run: () => runCellShiftCommand(option.command),
      })),
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        enabled: zoom < 200,
        id: "zoom-in",
        label: t("status.zoomIn"),
        menuGroup: 0,
        run: () => onZoomChange(stepSpreadsheetZoom(zoom, 1)),
      },
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        enabled: zoom > 50,
        id: "zoom-out",
        label: t("status.zoomOut"),
        menuGroup: 0,
        run: () => onZoomChange(stepSpreadsheetZoom(zoom, -1)),
      },
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        enabled: zoom !== 100,
        id: "zoom-reset",
        label: t("status.resetZoom"),
        menuGroup: 0,
        run: () => onZoomChange(100),
      },
      ...freeze.options.map((option) => ({
        category: "view" as const,
        categoryLabel: categoryLabels.view,
        descriptor: option.command,
        enabled: option.enabled,
        id: getSpreadsheetSemanticCommandId(option.command),
        label: t(FREEZE_LABEL_KEYS[option.id]),
        menuGroup: 1,
        run: () => runToolbarCommand(option.command),
      })),
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        checked: splitPane.horizontalRatio !== null,
        enabled: !toolbarActions.viewModel.isEditing || !freeze.hasFrozenPanes,
        id: "split-horizontally",
        keywords: "split pane horizontal top bottom",
        label: t("view.splitHorizontally"),
        menuGroup: 1,
        run: () => onSplitPaneChange({
          ...splitPane,
          horizontalRatio: splitPane.horizontalRatio === null ? 0.5 : null,
        }),
      },
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        checked: splitPane.verticalRatio !== null,
        enabled: !toolbarActions.viewModel.isEditing || !freeze.hasFrozenPanes,
        id: "split-vertically",
        keywords: "split pane vertical left right",
        label: t("view.splitVertically"),
        menuGroup: 1,
        run: () => onSplitPaneChange({
          ...splitPane,
          verticalRatio: splitPane.verticalRatio === null ? 0.5 : null,
        }),
      },
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        enabled: splitPane.horizontalRatio !== null || splitPane.verticalRatio !== null,
        id: "remove-split-panes",
        keywords: "remove unsplit panes",
        label: t("view.removeSplit"),
        menuGroup: 1,
        run: () => onSplitPaneChange({
          horizontalRatio: null,
          verticalRatio: null,
        }),
      },
      ...viewModes.map((option) => ({
        category: "view" as const,
        categoryLabel: categoryLabels.view,
        checked: worksheetViewMode === option.mode,
        enabled: true,
        id: option.id,
        keywords: "worksheet page view print layout preview",
        label: t(option.label),
        menuGroup: 2,
        radioGroup: "worksheet-view-mode",
        run: () => {
          setWorksheetViewMode(option.mode);
          restoreWorksheetViewFocus(returnFocusToGrid);
        },
      })),
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        checked: showFormulaBar,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "view-formula-bar",
        keywords: "show hide formula bar",
        label: t("view.formulaBar"),
        menuGroup: 3,
        run: () => {
          setShowFormulaBar(!showFormulaBar);
          returnFocusToGrid();
        },
      },
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        checked: showFormulas,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "view-formulas",
        keywords: "show hide formulas",
        label: t("view.formulas"),
        menuGroup: 3,
        run: () => {
          setShowFormulas(!showFormulas);
          returnFocusToGrid();
        },
      },
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        checked: showHeadings,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "view-headings",
        keywords: "show hide worksheet headings row column headers",
        label: t("view.headings"),
        menuGroup: 3,
        run: () => {
          setShowHeadings(!showHeadings);
          returnFocusToGrid();
        },
      },
      {
        category: "view",
        categoryLabel: categoryLabels.view,
        checked: gridlines.checked,
        descriptor: gridlines.command,
        enabled: gridlines.enabled,
        id: getSpreadsheetSemanticCommandId(gridlines.command),
        keywords: "show hide worksheet grid lines",
        label: t("toolbar.gridlines"),
        menuGroup: 3,
        run: () => runToolbarCommand(gridlines.command),
      },
      {
        category: "insert",
        categoryLabel: categoryLabels.insert,
        enabled: hyperlink.errorCode !== "editing",
        globalShortcuts: [{ key: "k", primary: true }],
        id: "insert-hyperlink",
        keywords: "link hyperlink url email cell range named range",
        label: t("hyperlink.insert"),
        menuGroup: 0,
        run: onOpenHyperlink,
        shortcut: "Ctrl+K",
      },
      ...(hyperlink.activateCommand ? [{
        category: "insert" as const,
        categoryLabel: categoryLabels.insert,
        descriptor: hyperlink.activateCommand,
        enabled: true,
        id: getSpreadsheetSemanticCommandId(hyperlink.activateCommand),
        keywords: "open follow activate link hyperlink",
        label: t("hyperlink.open"),
        menuGroup: 0,
        menuVisible: false,
        run: () => {
          getSpreadsheetSessionRuntimeBinding().session.hyperlinks.execute(
            hyperlink.activateCommand!,
          );
          returnFocusToGrid();
        },
      }] : []),
      ...(hyperlink.removeCommand ? [{
        category: "insert" as const,
        categoryLabel: categoryLabels.insert,
        descriptor: hyperlink.removeCommand,
        enabled: true,
        id: getSpreadsheetSemanticCommandId(hyperlink.removeCommand),
        keywords: "remove delete unlink hyperlink",
        label: t("hyperlink.remove"),
        menuGroup: 0,
        menuVisible: false,
        run: () => {
          getSpreadsheetSessionRuntimeBinding().session.hyperlinks.execute(
            hyperlink.removeCommand!,
          );
          returnFocusToGrid();
        },
      }] : []),
      {
        category: "insert",
        categoryLabel: categoryLabels.insert,
        enabled: !toolbarActions.viewModel.isEditing,
        globalShortcuts: [{ key: "t", primary: true }],
        id: "create-table",
        label: t("createTable.title"),
        menuGroup: 0,
        run: onCreateTable,
        shortcut: "Ctrl+T",
      },
      ...formulaSuggestions.options.map((option) => ({
        category: "insert" as const,
        categoryLabel: categoryLabels.insert,
        descriptor: option.command,
        enabled: option.enabled,
        globalShortcuts: option.function === "sum"
          ? [{ alt: true, code: "Equal", key: "=" }]
          : undefined,
        id: getSpreadsheetSemanticCommandId(option.command),
        keywords: `formula function ${option.function} total calculation`,
        label: t(formulaSuggestionLabelKeys[option.function]),
        menuGroup: 0,
        run: () => runFormulaSuggestionCommand(option.command),
        shortcut: option.function === "sum" ? "Alt+=" : undefined,
      })),
      {
        category: "insert",
        categoryLabel: categoryLabels.insert,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "insert-chart",
        label: t("toolbar.insertChart"),
        menuGroup: 0,
        run: onInsertChart,
      },
      {
        category: "insert",
        categoryLabel: categoryLabels.insert,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "insert-pivot-table",
        label: t("toolbar.insertPivotTable"),
        menuGroup: 0,
        run: onInsertPivotTable,
      },
      ...([
        [gridStructuralCommands.insertRowsAbove, t("contextMenu.insertRowsAbove")],
        [gridStructuralCommands.insertRowsBelow, t("contextMenu.insertRowsBelow")],
        [gridStructuralCommands.insertColumnsLeft, t("contextMenu.insertColumnsLeft")],
        [gridStructuralCommands.insertColumnsRight, t("contextMenu.insertColumnsRight")],
      ] as const).flatMap(([item, label]) => item ? [{
        category: "insert" as const,
        categoryLabel: categoryLabels.insert,
        descriptor: item.command,
        enabled: item.enabled && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(item.command),
        label,
        menuGroup: 1,
        run: () => runGridContextCommand(item),
      }] : []),
      ...([
        [gridStructuralCommands.deleteRows, t("contextMenu.deleteRows")],
        [gridStructuralCommands.deleteColumns, t("contextMenu.deleteColumns")],
      ] as const).flatMap(([item, label]) => item ? [{
        category: "edit" as const,
        categoryLabel: categoryLabels.edit,
        descriptor: item.command,
        enabled: item.enabled && !toolbarActions.viewModel.isEditing,
        id: getSpreadsheetSemanticCommandId(item.command),
        label,
        menuGroup: 3,
        run: () => runGridContextCommand(item),
      }] : []),
      ...displayFormatOptions.map((option) => {
        const descriptor: SpreadsheetToolbarCommand = {
          kind: "setDisplayFormat",
          displayFormat: option.displayFormat,
        };
        return {
          category: "format" as const,
          categoryLabel: categoryLabels.format,
          checked: option.displayFormat === formattingModel.currentDisplayFormat
            || (!option.displayFormat && !formattingModel.currentDisplayFormat),
          descriptor,
          enabled: !toolbarActions.viewModel.isEditing,
          id: `format-number-${option.id}`,
          label: t(option.labelKey),
          menuGroup: 0,
          menuVisible: false,
          radioGroup: "number-format",
          run: () => runToolbarCommand(descriptor),
        };
      }),
      ...APP_MENU_FONT_SIZES.map((fontSize) => {
        const descriptor: SpreadsheetToolbarCommand = {
          kind: "setFontSize",
          fontSize,
        };
        return {
          category: "format" as const,
          categoryLabel: categoryLabels.format,
          checked: formattingModel.currentFontSize === fontSize,
          descriptor,
          enabled: !toolbarActions.viewModel.isEditing,
          id: `format-font-size-${fontSize}`,
          label: String(fontSize),
          menuGroup: 0,
          menuVisible: false,
          radioGroup: "font-size",
          run: () => runToolbarCommand(descriptor),
        };
      }),
      styleCommand("bold", t("toolbar.bold"), "Ctrl+B"),
      styleCommand("italic", t("toolbar.italic"), "Ctrl+I"),
      styleCommand("underline", t("toolbar.underline"), "Ctrl+U"),
      styleCommand("strikethrough", t("toolbar.strikethrough")),
      alignCommand("left", t("toolbar.alignLeft")),
      alignCommand("center", t("toolbar.alignCenter")),
      alignCommand("right", t("toolbar.alignRight")),
      ...formattingModel.verticalAligns.map((option) => ({
        category: "format" as const,
        categoryLabel: categoryLabels.format,
        checked: option.active,
        descriptor: option.command,
        enabled: option.enabled,
        id: getSpreadsheetSemanticCommandId(option.command),
        label: option.verticalAlign === "top"
          ? t("toolbar.alignTop")
          : option.verticalAlign === "middle"
            ? t("toolbar.alignMiddle")
            : t("toolbar.alignBottom"),
        menuGroup: 1,
        menuVisible: false,
        run: () => runToolbarCommand(option.command),
      })),
      ...formattingModel.wrapStyles.map((option) => ({
        category: "format" as const,
        categoryLabel: categoryLabels.format,
        checked: option.active,
        descriptor: option.command,
        enabled: option.enabled,
        id: getSpreadsheetSemanticCommandId(option.command),
        label: option.wrapStyle === "wrap"
          ? t("toolbar.textWrapping.wrap")
          : option.wrapStyle === "clip"
            ? t("toolbar.textWrapping.clip")
            : t("toolbar.textWrapping.overflow"),
        menuGroup: 1,
        menuVisible: false,
        run: () => runToolbarCommand(option.command),
      })),
      {
        category: "format",
        categoryLabel: categoryLabels.format,
        descriptor: merge.primary.command,
        enabled: merge.primary.enabled,
        id: getSpreadsheetSemanticCommandId(merge.primary.command),
        label: merge.primary.state === "splitSelection"
          ? t("toolbar.merge.splitSelection")
          : t("toolbar.merge.selectedCells"),
        menuGroup: 2,
        run: () => runToolbarCommand(merge.primary.command),
      },
      ...merge.options
        .filter((option) => option.mode !== "all")
        .map((option) => ({
          category: "format" as const,
          categoryLabel: categoryLabels.format,
          descriptor: option.command,
          enabled: option.enabled,
          id: getSpreadsheetSemanticCommandId(option.command),
          label: option.mode === "horizontal"
            ? t("toolbar.merge.horizontal")
            : t("toolbar.merge.vertical"),
          menuGroup: 2,
          menuVisible: false,
          run: () => runToolbarCommand(option.command),
        })),
      ...clear.options.map((option) => ({
        category: option.id === "formatting" ? "format" as const : "edit" as const,
        categoryLabel: option.id === "formatting" ? categoryLabels.format : categoryLabels.edit,
        descriptor: option.command,
        enabled: option.enabled,
        id: getSpreadsheetSemanticCommandId(option.command),
        label: option.id === "content"
          ? t("toolbar.clearContent")
          : option.id === "formatting"
            ? t("toolbar.clearFormatting")
            : t("toolbar.clearAll"),
        menuGroup: 2,
        ...(option.id === "formatting" ? {} : { menuVisible: false }),
        run: () => runToolbarCommand(option.command),
      })),
      {
        category: "format",
        categoryLabel: categoryLabels.format,
        checked: conditionalFormatPanelOpen,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "conditional-formatting",
        label: t("toolbar.conditionalFormatting"),
        menuGroup: 3,
        run: onToggleConditionalFormatPanel,
      },
      {
        category: "data",
        categoryLabel: categoryLabels.data,
        enabled: removeDuplicates.enabled,
        id: "remove-duplicates",
        keywords: "deduplicate unique repeated rows cleanup",
        label: t("toolbar.removeDuplicates"),
        menuGroup: 1,
        run: onOpenRemoveDuplicates,
      },
      {
        category: "data",
        categoryLabel: categoryLabels.data,
        descriptor: trimWhitespace.command ?? undefined,
        enabled: trimWhitespace.enabled,
        id: trimWhitespace.command
          ? getSpreadsheetSemanticCommandId(trimWhitespace.command)
          : "trim-whitespace",
        keywords: "clean normalize leading trailing extra spaces whitespace",
        label: t("trimWhitespace.title"),
        menuGroup: 1,
        run: () => {
          if (trimWhitespace.command) {
            getSpreadsheetSessionRuntimeBinding().session.trimWhitespace.execute(
              trimWhitespace.command,
            );
          }
          returnFocusToGrid();
        },
      },
      {
        category: "data",
        categoryLabel: categoryLabels.data,
        enabled: textToColumns.enabled,
        id: "text-to-columns",
        keywords: "split delimiter quote columns cleanup destination",
        label: t("textToColumns.title"),
        menuGroup: 1,
        run: onOpenTextToColumns,
      },
      {
        category: "data",
        categoryLabel: categoryLabels.data,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "named-range-manager",
        keywords: "defined names name manager scope workbook worksheet reference",
        label: t("namedRanges.title"),
        menuGroup: 2,
        run: onOpenNamedRangeManager,
      },
      {
        category: "data",
        categoryLabel: categoryLabels.data,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "data-validation",
        label: t("dataValidation.title"),
        menuGroup: 2,
        run: onOpenDataValidation,
      },
      {
        category: "data",
        categoryLabel: categoryLabels.data,
        checked: filter.primary.active,
        descriptor: filter.primary.command,
        enabled: filter.primary.enabled,
        id: getSpreadsheetSemanticCommandId(filter.primary.command),
        label: filter.primary.active ? t("contextMenu.clearFilter") : t("contextMenu.createFilter"),
        menuGroup: 0,
        run: () => runToolbarCommand(filter.primary.command),
      },
      {
        category: "tools",
        categoryLabel: categoryLabels.tools,
        enabled: true,
        globalShortcuts: [{ alt: true, key: "/" }],
        id: "command-finder",
        label: t("commandFinder.open"),
        menuGroup: 0,
        menuVisible: false,
        run: onOpenCommandFinder,
        shortcut: "Alt+/",
      },
    ];
  }, [
    conditionalFormatPanelOpen,
    cellShifts,
    deleteCellsDialogEnabled,
    delimitedText,
    formatting,
    fill,
    formulaSuggestions,
    gridContextMenu,
    hyperlink,
    headerFooter,
    historyClipboard,
    insertCellsDialogEnabled,
    nativeWorkbook,
    onOpenNamedRangeManager,
    onCreateTable,
    onOpenDataValidation,
    onOpenDeleteCells,
    onFind,
    onGoTo,
    onInsertChart,
    onInsertPivotTable,
    onOpenFillSeries,
    onOpenInsertCells,
    onOpenHyperlink,
    onOpenPasteSpecial,
    onOpenRemoveDuplicates,
    onOpenTextToColumns,
    onOpenCommandFinder,
    onPrint,
    onOpenSettings,
    onReplace,
    onSplitPaneChange,
    onToggleConditionalFormatPanel,
    onZoomChange,
    pageBreaks,
    pasteSpecialDialogEnabled,
    printArea,
    repeatTitles,
    removeDuplicates,
    returnFocusToGrid,
    showFormulaBar,
    showFormulas,
    showHeadings,
    splitPane,
    t,
    toolbar,
    toolbarActions,
    textToColumns,
    trimWhitespace,
    worksheetViewMode,
    zoom,
  ]);

  return { commands, settings, toolbar };
}
