import { ToolbarActionsSection } from "./toolbar-actions-section";
import { ToolbarAlignmentSection } from "./toolbar-alignment-section";
import { ToolbarHistoryClipboardSection } from "./toolbar-history-clipboard-section";
import { ToolbarNumberFontSection } from "./toolbar-number-font-section";
import { ToolbarTextStyleSection } from "./toolbar-text-style-section";
import { ToolbarCompactActionsSection } from "./toolbar-compact-actions-section";
import { useEffect, useState, type KeyboardEvent as ReactKeyboardEvent } from "react";
import { SearchIcon } from "./icons";
import { ToolButton } from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import {
  getSpreadsheetCommand,
  type SpreadsheetCommandRegistry,
} from "./use-spreadsheet-command-registry";
import { useToolbarFormattingModel } from "./use-toolbar-formatting-model";
import { FormulaSuggestionPicker } from "./toolbar-formula-suggestion-picker";

interface ToolbarProps {
  conditionalFormatPanelOpen: boolean;
  delimitedTextImportError: string | null;
  registry: SpreadsheetCommandRegistry;
}

export function Toolbar({
  conditionalFormatPanelOpen,
  delimitedTextImportError,
  registry,
}: ToolbarProps) {
  const { t } = useUiStrings();
  const { commands, toolbar } = registry;
  const { isEditing } = toolbar.historyClipboard;
  const actions = toolbar.actions;
  const formatting = useToolbarFormattingModel();
  const [compact, setCompact] = useState(false);
  const runCommand = (id: string) => getSpreadsheetCommand(commands, id)?.run();
  const textToColumnsCommand = getSpreadsheetCommand(commands, "text-to-columns");
  const removeDuplicatesCommand = getSpreadsheetCommand(commands, "remove-duplicates");
  const trimWhitespaceCommand = getSpreadsheetCommand(commands, "trim-whitespace");

  useEffect(() => {
    if (typeof window.matchMedia !== "function") return undefined;
    const query = window.matchMedia("(max-width: 1100px)");
    const update = () => setCompact(query.matches);
    update();
    query.addEventListener("change", update);
    return () => query.removeEventListener("change", update);
  }, []);

  const handleToolbarKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return;
    const buttons = Array.from(
      event.currentTarget.querySelectorAll<HTMLButtonElement>("button:not(:disabled)"),
    );
    if (buttons.length === 0) return;
    const current = buttons.indexOf(document.activeElement as HTMLButtonElement);
    const next = event.key === "Home"
      ? 0
      : event.key === "End"
        ? buttons.length - 1
        : event.key === "ArrowRight"
          ? (current + 1 + buttons.length) % buttons.length
          : (current - 1 + buttons.length) % buttons.length;
    event.preventDefault();
    buttons[next]?.focus();
  };

  return (
    <div className="border-b border-gray-300 bg-gray-50">
      <div
        className="flex h-[34px] items-center gap-1 px-2"
        data-testid="toolbar-main"
        role="toolbar"
        aria-label={t("toolbar.main")}
        onKeyDown={handleToolbarKeyDown}
      >
        <div className="flex items-center" role="group" aria-label={t("toolbar.group.historyClipboard")}>
          <ToolbarHistoryClipboardSection
            commands={commands}
            compact={compact}
            viewModel={toolbar.historyClipboard}
          />
        </div>
        <div className="flex items-center" role="group" aria-label={t("toolbar.group.numberFont")}>
          <ToolbarNumberFontSection compact={compact} formatting={formatting} />
        </div>
        <div className="flex items-center" role="group" aria-label={t("toolbar.group.textStyle")}>
          <ToolbarTextStyleSection
            compact={compact}
            conditionalFormatPanelOpen={conditionalFormatPanelOpen}
            disabled={isEditing}
            formatting={formatting}
            onToggleConditionalFormatPanel={() => runCommand("conditional-formatting")}
          />
        </div>
        {!compact ? (
          <div className="flex items-center" role="group" aria-label={t("toolbar.group.alignment")}>
            <ToolbarAlignmentSection formatting={formatting} />
          </div>
        ) : null}
        <div className="flex items-center" role="group" aria-label={t("toolbar.group.dataInsert")}>
          <FormulaSuggestionPicker commands={commands} />
          {compact ? (
            <ToolbarCompactActionsSection
              model={actions}
              formatting={formatting}
              conditionalFormatPanelOpen={conditionalFormatPanelOpen}
              onCreateTable={() => runCommand("create-table")}
              onFind={() => runCommand("find")}
              onInsertChart={() => runCommand("insert-chart")}
              onInsertPivotTable={() => runCommand("insert-pivot-table")}
              onOpenSettings={() => runCommand("settings")}
              onRemoveDuplicates={() => runCommand("remove-duplicates")}
              removeDuplicatesEnabled={removeDuplicatesCommand?.enabled ?? false}
              onTrimWhitespace={() => runCommand("trim-whitespace")}
              trimWhitespaceEnabled={trimWhitespaceCommand?.enabled ?? false}
              onTextToColumns={() => runCommand("text-to-columns")}
              textToColumnsEnabled={textToColumnsCommand?.enabled ?? false}
              onToggleConditionalFormatPanel={() => runCommand("conditional-formatting")}
            />
          ) : (
            <ToolbarActionsSection
              model={actions}
              commands={commands}
              delimitedTextImportError={delimitedTextImportError}
              onCreateTable={() => runCommand("create-table")}
              onFind={() => runCommand("find")}
              onInsertChart={() => runCommand("insert-chart")}
              onInsertPivotTable={() => runCommand("insert-pivot-table")}
              onOpenSettings={() => runCommand("settings")}
              onRemoveDuplicates={() => runCommand("remove-duplicates")}
              removeDuplicatesEnabled={removeDuplicatesCommand?.enabled ?? false}
              onTrimWhitespace={() => runCommand("trim-whitespace")}
              trimWhitespaceEnabled={trimWhitespaceCommand?.enabled ?? false}
              onTextToColumns={() => runCommand("text-to-columns")}
              textToColumnsEnabled={textToColumnsCommand?.enabled ?? false}
            />
          )}
        </div>
        <ToolButton
          className="ml-auto"
          title={`${t("commandFinder.open")} (Alt+/)`}
          onClick={() => runCommand("command-finder")}
        >
          <SearchIcon />
        </ToolButton>
      </div>
    </div>
  );
}
