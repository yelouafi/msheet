import { useEffect, useMemo, useRef, useState } from "react";
import {
  readTextFromBrowserClipboard,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import { SearchIcon } from "./icons";
import { SettingsModal } from "./toolbar-settings-modal";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useToolbarActionsModel } from "./use-toolbar-actions-model";
import { useToolbarFormattingModel } from "./use-toolbar-formatting-model";
import { useToolbarHistoryClipboardModel } from "./use-toolbar-history-clipboard-model";
import { useUiStrings } from "./ui-i18n";
import { stepSpreadsheetZoom } from "./spreadsheet-zoom";
import { publishUiFeedback } from "../ui-feedback";

interface CommandFinderProps {
  conditionalFormatPanelOpen: boolean;
  onClose: () => void;
  onCreateTable: () => void;
  onFind: () => void;
  onGoTo: () => void;
  onInsertChart: () => void;
  onInsertPivotTable: () => void;
  onReplace: () => void;
  onToggleConditionalFormatPanel: () => void;
  onZoomChange: (zoom: number) => void;
  open: boolean;
  zoom: number;
}

interface FinderCommand {
  category: string;
  enabled: boolean;
  id: string;
  keywords?: string;
  label: string;
  run: () => void;
  shortcut?: string;
}

function normalizeSearch(value: string): string {
  return value.trim().toLocaleLowerCase();
}

export function CommandFinder({
  conditionalFormatPanelOpen,
  onClose,
  onCreateTable,
  onFind,
  onGoTo,
  onInsertChart,
  onInsertPivotTable,
  onReplace,
  onToggleConditionalFormatPanel,
  onZoomChange,
  open,
  zoom,
}: CommandFinderProps) {
  const { t } = useUiStrings();
  const inputRef = useRef<HTMLInputElement>(null);
  const returnFocusToGrid = useGridFocusReturn();
  const historyClipboard = useToolbarHistoryClipboardModel();
  const formatting = useToolbarFormattingModel();
  const toolbarActions = useToolbarActionsModel();
  const [query, setQuery] = useState("");
  const [activeIndex, setActiveIndex] = useState(0);
  const [settingsOpen, setSettingsOpen] = useState(false);

  const commands = useMemo<FinderCommand[]>(() => {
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
    const merge = {
      ...toolbarActions.viewModel.merge,
      ...toolbarActions.actions.merge,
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
      id: "bold" | "italic" | "underline" | "strikethrough",
      label: string,
      shortcut?: string,
    ): FinderCommand => {
      const option = textStyles.get(id);
      return {
        category: t("commandFinder.category.format"),
        enabled: option?.enabled ?? false,
        id: `format-${id}`,
        label: label.replace(/\s+\([^)]*\)$/, ""),
        run: () => option ? formattingModel.dispatchCommand(option.command) : undefined,
        shortcut,
      };
    };
    const alignCommand = (
      id: "left" | "center" | "right",
      label: string,
    ): FinderCommand => {
      const option = horizontalAligns.get(id);
      return {
        category: t("commandFinder.category.format"),
        enabled: option?.enabled ?? false,
        id: `align-${id}`,
        label,
        run: () => option ? formattingModel.dispatchCommand(option.command) : undefined,
      };
    };

    return [
      {
        category: t("commandFinder.category.edit"),
        enabled: true,
        id: "undo",
        label: t("toolbar.undo"),
        run: () => runHistory(history.undoCommand),
        shortcut: "Ctrl+Z",
      },
      {
        category: t("commandFinder.category.edit"),
        enabled: true,
        id: "redo",
        label: t("toolbar.redo"),
        run: () => runHistory(history.redoCommand),
        shortcut: "Ctrl+Shift+Z",
      },
      {
        category: t("commandFinder.category.edit"),
        enabled: !historyClipboard.viewModel.isEditing,
        id: "copy",
        label: t("toolbar.copy"),
        run: copy,
        shortcut: "Ctrl+C",
      },
      {
        category: t("commandFinder.category.edit"),
        enabled: !historyClipboard.viewModel.isEditing,
        id: "cut",
        label: t("toolbar.cut"),
        run: cut,
        shortcut: "Ctrl+X",
      },
      {
        category: t("commandFinder.category.edit"),
        enabled: !historyClipboard.viewModel.isEditing,
        id: "paste",
        label: t("toolbar.paste"),
        run: paste,
        shortcut: "Ctrl+V",
      },
      {
        category: t("commandFinder.category.edit"),
        enabled: !toolbarActions.viewModel.isEditing,
        id: "find",
        keywords: "search",
        label: t("find.title"),
        run: onFind,
        shortcut: "Ctrl+F",
      },
      {
        category: t("commandFinder.category.edit"),
        enabled: !toolbarActions.viewModel.isEditing,
        id: "replace",
        label: t("find.replaceTitle"),
        run: onReplace,
        shortcut: "Ctrl+H",
      },
      {
        category: t("commandFinder.category.edit"),
        enabled: !toolbarActions.viewModel.isEditing,
        id: "go-to",
        keywords: "cell reference name",
        label: t("goTo.title"),
        run: onGoTo,
        shortcut: "Ctrl+G",
      },
      styleCommand("bold", t("toolbar.bold"), "Ctrl+B"),
      styleCommand("italic", t("toolbar.italic"), "Ctrl+I"),
      styleCommand("underline", t("toolbar.underline"), "Ctrl+U"),
      styleCommand("strikethrough", t("toolbar.strikethrough")),
      alignCommand("left", t("toolbar.alignLeft")),
      alignCommand("center", t("toolbar.alignCenter")),
      alignCommand("right", t("toolbar.alignRight")),
      {
        category: t("commandFinder.category.format"),
        enabled: merge.primary.enabled,
        id: "merge",
        label: merge.primary.state === "splitSelection"
          ? t("toolbar.merge.splitSelection")
          : t("toolbar.merge.selectedCells"),
        run: () => merge.dispatchCommand(merge.primary.command),
      },
      {
        category: t("commandFinder.category.format"),
        enabled: clear.options.find((option) => option.id === "formatting")?.enabled ?? false,
        id: "clear-formatting",
        label: t("toolbar.clearFormatting"),
        run: () => {
          const option = clear.options.find((candidate) => candidate.id === "formatting");
          if (option) clear.dispatchCommand(option.command);
        },
      },
      {
        category: t("commandFinder.category.data"),
        enabled: filter.primary.enabled,
        id: "filter",
        label: filter.primary.active ? t("contextMenu.clearFilter") : t("contextMenu.createFilter"),
        run: () => filter.dispatchCommand(filter.primary.command),
      },
      {
        category: t("commandFinder.category.insert"),
        enabled: !toolbarActions.viewModel.isEditing,
        id: "create-table",
        label: t("createTable.title"),
        run: onCreateTable,
        shortcut: "Ctrl+T",
      },
      {
        category: t("commandFinder.category.insert"),
        enabled: !toolbarActions.viewModel.isEditing,
        id: "insert-chart",
        label: t("toolbar.insertChart"),
        run: onInsertChart,
      },
      {
        category: t("commandFinder.category.insert"),
        enabled: !toolbarActions.viewModel.isEditing,
        id: "insert-pivot-table",
        label: t("toolbar.insertPivotTable"),
        run: onInsertPivotTable,
      },
      {
        category: t("commandFinder.category.format"),
        enabled: !toolbarActions.viewModel.isEditing,
        id: "conditional-formatting",
        label: conditionalFormatPanelOpen
          ? t("commandFinder.closeConditionalFormatting")
          : t("toolbar.conditionalFormatting"),
        run: onToggleConditionalFormatPanel,
      },
      {
        category: t("commandFinder.category.view"),
        enabled: zoom < 200,
        id: "zoom-in",
        label: t("status.zoomIn"),
        run: () => onZoomChange(stepSpreadsheetZoom(zoom, 1)),
      },
      {
        category: t("commandFinder.category.view"),
        enabled: zoom > 50,
        id: "zoom-out",
        label: t("status.zoomOut"),
        run: () => onZoomChange(stepSpreadsheetZoom(zoom, -1)),
      },
      {
        category: t("commandFinder.category.view"),
        enabled: zoom !== 100,
        id: "zoom-reset",
        label: t("status.resetZoom"),
        run: () => onZoomChange(100),
      },
      {
        category: t("commandFinder.category.tools"),
        enabled: true,
        id: "settings",
        label: t("toolbar.settings"),
        run: () => setSettingsOpen(true),
      },
    ];
  }, [
    conditionalFormatPanelOpen,
    formatting,
    historyClipboard,
    onCreateTable,
    onFind,
    onGoTo,
    onInsertChart,
    onInsertPivotTable,
    onReplace,
    onToggleConditionalFormatPanel,
    onZoomChange,
    returnFocusToGrid,
    t,
    toolbarActions,
    zoom,
  ]);

  const filteredCommands = useMemo(() => {
    const normalized = normalizeSearch(query);
    if (!normalized) return commands.slice(0, 12);
    return commands
      .filter((command) => normalizeSearch(
        `${command.label} ${command.category} ${command.keywords ?? ""}`,
      ).includes(normalized))
      .slice(0, 12);
  }, [commands, query]);

  useEffect(() => {
    if (!open) return;
    setQuery("");
    setActiveIndex(0);
    requestAnimationFrame(() => inputRef.current?.focus());
  }, [open]);

  useEffect(() => {
    setActiveIndex((index) => Math.min(index, Math.max(0, filteredCommands.length - 1)));
  }, [filteredCommands.length]);

  const execute = (command: FinderCommand | undefined) => {
    if (!command?.enabled) return;
    if (command.id === "settings") {
      command.run();
      return;
    }
    onClose();
    command.run();
  };

  const settings = {
    ...toolbarActions.viewModel.settings,
    ...toolbarActions.actions.settings,
  };

  return (
    <>
      {open && !settingsOpen ? (
        <div
          className="fixed inset-0 z-[120] flex items-start justify-center bg-black/20 px-4 pt-[12vh]"
          data-testid="command-finder-layer"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) onClose();
          }}
        >
          <div
            role="dialog"
            aria-modal="true"
            aria-label={t("commandFinder.title")}
            className="w-full max-w-[620px] overflow-hidden rounded-xl border border-gray-200 bg-white shadow-[0_24px_70px_rgba(15,23,42,0.28)]"
          >
            <div className="flex items-center gap-2 border-b border-gray-200 px-3">
              <SearchIcon />
              <input
                ref={inputRef}
                type="text"
                data-testid="command-finder-input"
                className="h-12 min-w-0 flex-1 bg-transparent text-[15px] text-gray-900 outline-none placeholder:text-gray-400"
                placeholder={t("commandFinder.placeholder")}
                value={query}
                onChange={(event) => {
                  setQuery(event.target.value);
                  setActiveIndex(0);
                }}
                onKeyDown={(event) => {
                  if (event.key === "Escape") {
                    event.preventDefault();
                    onClose();
                  } else if (event.key === "ArrowDown") {
                    event.preventDefault();
                    setActiveIndex((index) => Math.min(filteredCommands.length - 1, index + 1));
                  } else if (event.key === "ArrowUp") {
                    event.preventDefault();
                    setActiveIndex((index) => Math.max(0, index - 1));
                  } else if (event.key === "Enter") {
                    event.preventDefault();
                    execute(filteredCommands[activeIndex]);
                  }
                }}
              />
              <kbd className="rounded border border-gray-200 bg-gray-50 px-1.5 py-0.5 text-[10px] text-gray-500">Esc</kbd>
            </div>
            <div className="max-h-[420px] overflow-y-auto p-1.5" role="listbox">
              {filteredCommands.length > 0 ? filteredCommands.map((command, index) => (
                <button
                  key={command.id}
                  type="button"
                  role="option"
                  aria-selected={index === activeIndex}
                  disabled={!command.enabled}
                  className={`flex min-h-11 w-full items-center gap-3 rounded-lg px-3 text-left ${
                    index === activeIndex ? "bg-blue-50" : "hover:bg-gray-50"
                  } disabled:cursor-not-allowed disabled:opacity-40`}
                  onMouseEnter={() => setActiveIndex(index)}
                  onClick={() => execute(command)}
                >
                  <span className="min-w-0 flex-1">
                    <span className="block truncate text-[13px] font-medium text-gray-900">{command.label}</span>
                    <span className="block text-[11px] text-gray-500">{command.category}</span>
                  </span>
                  {command.shortcut ? (
                    <kbd className="shrink-0 rounded border border-gray-200 bg-white px-1.5 py-0.5 text-[10px] text-gray-500">
                      {command.shortcut}
                    </kbd>
                  ) : null}
                </button>
              )) : (
                <div className="px-4 py-10 text-center text-[13px] text-gray-500">
                  {t("commandFinder.noResults")}
                </div>
              )}
            </div>
            <div className="flex items-center justify-between border-t border-gray-100 bg-gray-50 px-3 py-2 text-[10px] text-gray-500">
              <span>{t("commandFinder.hintNavigate")}</span>
              <span>{t("commandFinder.hintOpen")}</span>
            </div>
          </div>
        </div>
      ) : null}
      {settingsOpen ? (
        <SettingsModal
          initialSettings={settings.settings}
          initialDisplayLanguage={settings.displayLanguage}
          onCancel={() => {
            setSettingsOpen(false);
            onClose();
          }}
          onSave={(nextSettings, nextDisplayLanguage) => {
            settings.dispatchCommand(settings.createSetSettingsCommand(nextSettings));
            settings.setDisplayLanguage(nextDisplayLanguage);
            setSettingsOpen(false);
            onClose();
          }}
        />
      ) : null}
    </>
  );
}
