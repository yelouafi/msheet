import { useMemo } from "react";
import {
  readTextFromBrowserClipboard,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useToolbarActionsModel, type ToolbarSettingsModel } from "./use-toolbar-actions-model";
import { useToolbarFormattingModel } from "./use-toolbar-formatting-model";
import { useToolbarHistoryClipboardModel } from "./use-toolbar-history-clipboard-model";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import { stepSpreadsheetZoom } from "./spreadsheet-zoom";
import type { DelimitedTextFileCommands } from "./use-delimited-text-file-commands";
import { publishUiFeedback } from "../ui-feedback";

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
  key: string;
  primary?: boolean;
  shift?: boolean;
}

export interface SpreadsheetCommandRegistryItem {
  category: SpreadsheetCommandCategory;
  categoryLabel: string;
  checked?: boolean;
  enabled: boolean;
  globalShortcuts?: readonly SpreadsheetCommandShortcut[];
  id: string;
  keywords?: string;
  label: string;
  menuGroup: number;
  menuVisible?: boolean;
  run: () => void;
  shortcut?: string;
}

interface UseSpreadsheetCommandRegistryOptions {
  conditionalFormatPanelOpen: boolean;
  delimitedText: DelimitedTextFileCommands;
  onCreateTable: () => void;
  onFind: () => void;
  onGoTo: () => void;
  onInsertChart: () => void;
  onInsertPivotTable: () => void;
  onOpenCommandFinder: () => void;
  onOpenSettings: () => void;
  onReplace: () => void;
  onToggleConditionalFormatPanel: () => void;
  onZoomChange: (zoom: number) => void;
  zoom: number;
}

export interface SpreadsheetCommandRegistry {
  commands: readonly SpreadsheetCommandRegistryItem[];
  settings: ToolbarSettingsModel;
}

const FREEZE_LABEL_KEYS = {
  "freeze-first-column": "toolbar.freezeFirstColumn",
  "freeze-panes": "toolbar.freezePanes",
  "freeze-top-row": "toolbar.freezeTopRow",
  unfreeze: "toolbar.unfreezePanes",
} as const satisfies Record<string, UiMessageKey>;

function matchesModifier(actual: boolean, expected: boolean | undefined): boolean {
  return actual === (expected ?? false);
}

export function matchesSpreadsheetCommandShortcut(
  command: SpreadsheetCommandRegistryItem,
  event: KeyboardEvent,
): boolean {
  return command.globalShortcuts?.some((shortcut) => (
    event.key.toLowerCase() === shortcut.key.toLowerCase()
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
  onCreateTable,
  onFind,
  onGoTo,
  onInsertChart,
  onInsertPivotTable,
  onOpenCommandFinder,
  onOpenSettings,
  onReplace,
  onToggleConditionalFormatPanel,
  onZoomChange,
  zoom,
}: UseSpreadsheetCommandRegistryOptions): SpreadsheetCommandRegistry {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const historyClipboard = useToolbarHistoryClipboardModel();
  const formatting = useToolbarFormattingModel();
  const toolbarActions = useToolbarActionsModel();
  const settings: ToolbarSettingsModel = {
    ...toolbarActions.viewModel.settings,
    ...toolbarActions.actions.settings,
  };

  const commands = useMemo<SpreadsheetCommandRegistryItem[]>(() => {
    const history = historyClipboard.commands;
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
    const runHistory = (command: Parameters<typeof history.dispatchCommand>[0]) => {
      const result = history.dispatchCommand(command);
      if (result.handled) returnFocusToGrid();
      return result;
    };
    const copy = () => {
      const result = runHistory(history.copyCommand);
      if (result.clipboardText !== undefined) {
        writeTextToBrowserClipboard(result.clipboardText);
        publishUiFeedback({ code: "copied" });
      }
    };
    const cut = () => {
      const result = runHistory(history.cutCommand);
      if (result.clipboardText !== undefined) {
        writeTextToBrowserClipboard(result.clipboardText);
        publishUiFeedback({ code: "cut" });
      }
    };
    const paste = () => {
      const result = history.dispatchCommand(history.pasteCommand);
      if (!result.handled) {
        readTextFromBrowserClipboard((text) => {
          const pasted = history.dispatchCommand(history.createPasteTextCommand(text));
          if (pasted.handled) publishUiFeedback({ code: "pasted" });
        });
      } else {
        publishUiFeedback({ code: "pasted" });
      }
      returnFocusToGrid();
    };
    const styleCommand = (
      id: "bold" | "italic" | "strikethrough" | "underline",
      label: string,
      shortcut?: string,
    ): SpreadsheetCommandRegistryItem => {
      const option = textStyles.get(id);
      return {
        category: "format",
        categoryLabel: categoryLabels.format,
        checked: option?.active ?? false,
        enabled: option?.enabled ?? false,
        id: `format-${id}`,
        label: label.replace(/\s+\([^)]*\)$/, ""),
        menuGroup: 0,
        run: () => option ? formattingModel.dispatchCommand(option.command) : undefined,
        shortcut,
      };
    };
    const alignCommand = (
      id: "center" | "left" | "right",
      label: string,
    ): SpreadsheetCommandRegistryItem => {
      const option = horizontalAligns.get(id);
      return {
        category: "format",
        categoryLabel: categoryLabels.format,
        checked: option?.active ?? false,
        enabled: option?.enabled ?? false,
        id: `align-${id}`,
        label,
        menuGroup: 1,
        run: () => option ? formattingModel.dispatchCommand(option.command) : undefined,
      };
    };

    return [
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "file-import-delimited",
        keywords: "open csv tsv",
        label: t("toolbar.importDelimitedText"),
        menuGroup: 0,
        run: delimitedText.openFilePicker,
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "file-export-csv",
        keywords: "download save",
        label: t("toolbar.exportCsv"),
        menuGroup: 1,
        run: () => delimitedText.exportFile("csv"),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "file-export-tsv",
        keywords: "download save",
        label: t("toolbar.exportTsv"),
        menuGroup: 1,
        run: () => delimitedText.exportFile("tsv"),
      },
      {
        category: "file",
        categoryLabel: categoryLabels.file,
        enabled: true,
        id: "settings",
        label: t("toolbar.settings"),
        menuGroup: 2,
        run: onOpenSettings,
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: true,
        id: "undo",
        label: t("toolbar.undo"),
        menuGroup: 0,
        run: () => runHistory(history.undoCommand),
        shortcut: "Ctrl+Z",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: true,
        id: "redo",
        label: t("toolbar.redo"),
        menuGroup: 0,
        run: () => runHistory(history.redoCommand),
        shortcut: "Ctrl+Shift+Z",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: !historyClipboard.viewModel.isEditing,
        id: "cut",
        label: t("toolbar.cut"),
        menuGroup: 1,
        run: cut,
        shortcut: "Ctrl+X",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: !historyClipboard.viewModel.isEditing,
        id: "copy",
        label: t("toolbar.copy"),
        menuGroup: 1,
        run: copy,
        shortcut: "Ctrl+C",
      },
      {
        category: "edit",
        categoryLabel: categoryLabels.edit,
        enabled: !historyClipboard.viewModel.isEditing,
        id: "paste",
        label: t("toolbar.paste"),
        menuGroup: 1,
        run: paste,
        shortcut: "Ctrl+V",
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
        enabled: option.enabled,
        id: `view-${option.id}`,
        label: t(FREEZE_LABEL_KEYS[option.id]),
        menuGroup: 1,
        run: () => freeze.dispatchCommand(option.command),
      })),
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
      styleCommand("bold", t("toolbar.bold"), "Ctrl+B"),
      styleCommand("italic", t("toolbar.italic"), "Ctrl+I"),
      styleCommand("underline", t("toolbar.underline"), "Ctrl+U"),
      styleCommand("strikethrough", t("toolbar.strikethrough")),
      alignCommand("left", t("toolbar.alignLeft")),
      alignCommand("center", t("toolbar.alignCenter")),
      alignCommand("right", t("toolbar.alignRight")),
      {
        category: "format",
        categoryLabel: categoryLabels.format,
        enabled: merge.primary.enabled,
        id: "merge",
        label: merge.primary.state === "splitSelection"
          ? t("toolbar.merge.splitSelection")
          : t("toolbar.merge.selectedCells"),
        menuGroup: 2,
        run: () => merge.dispatchCommand(merge.primary.command),
      },
      {
        category: "format",
        categoryLabel: categoryLabels.format,
        enabled: clear.options.find((option) => option.id === "formatting")?.enabled ?? false,
        id: "clear-formatting",
        label: t("toolbar.clearFormatting"),
        menuGroup: 2,
        run: () => {
          const option = clear.options.find((candidate) => candidate.id === "formatting");
          if (option) clear.dispatchCommand(option.command);
        },
      },
      {
        category: "format",
        categoryLabel: categoryLabels.format,
        checked: conditionalFormatPanelOpen,
        enabled: !toolbarActions.viewModel.isEditing,
        id: "conditional-formatting",
        label: conditionalFormatPanelOpen
          ? t("commandFinder.closeConditionalFormatting")
          : t("toolbar.conditionalFormatting"),
        menuGroup: 3,
        run: onToggleConditionalFormatPanel,
      },
      {
        category: "data",
        categoryLabel: categoryLabels.data,
        checked: filter.primary.active,
        enabled: filter.primary.enabled,
        id: "filter",
        label: filter.primary.active ? t("contextMenu.clearFilter") : t("contextMenu.createFilter"),
        menuGroup: 0,
        run: () => filter.dispatchCommand(filter.primary.command),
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
    delimitedText,
    formatting,
    historyClipboard,
    onCreateTable,
    onFind,
    onGoTo,
    onInsertChart,
    onInsertPivotTable,
    onOpenCommandFinder,
    onOpenSettings,
    onReplace,
    onToggleConditionalFormatPanel,
    onZoomChange,
    returnFocusToGrid,
    t,
    toolbarActions,
    zoom,
  ]);

  return { commands, settings };
}
