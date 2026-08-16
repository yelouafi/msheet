import { ToolbarActionsSection } from "./toolbar-actions-section";
import { ToolbarAlignmentSection } from "./toolbar-alignment-section";
import { ToolbarHistoryClipboardSection } from "./toolbar-history-clipboard-section";
import { ToolbarNumberFontSection } from "./toolbar-number-font-section";
import { ToolbarTextStyleSection } from "./toolbar-text-style-section";
import { ToolbarCompactActionsSection } from "./toolbar-compact-actions-section";
import { useRef, type KeyboardEvent as ReactKeyboardEvent } from "react";
import { SearchIcon } from "./icons";
import { ToolButton } from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import {
  getSpreadsheetCommand,
  type SpreadsheetCommandRegistry,
} from "./use-spreadsheet-command-registry";
import { useToolbarFormattingModel } from "./use-toolbar-formatting-model";
import { FormulaSuggestionPicker } from "./toolbar-formula-suggestion-picker";
import { useToolbarLayoutMode } from "./use-toolbar-layout-mode";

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
  const toolbarContentRef = useRef<HTMLDivElement>(null);
  const layoutMode = useToolbarLayoutMode(toolbarContentRef);
  const compact = layoutMode !== "full";
  const condensed = layoutMode === "condensed";
  const runCommand = (id: string) => getSpreadsheetCommand(commands, id)?.run();
  const textToColumnsCommand = getSpreadsheetCommand(commands, "text-to-columns");
  const removeDuplicatesCommand = getSpreadsheetCommand(commands, "remove-duplicates");
  const trimWhitespaceCommand = getSpreadsheetCommand(commands, "trim-whitespace");

  const handleToolbarKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return;
    if (event.target instanceof Element
      && event.target.closest('[role="menu"], [role="dialog"]')) return;
    const controls = Array.from(
      event.currentTarget.querySelectorAll<HTMLElement>(
        'button:not(:disabled), input:not(:disabled), [tabindex]:not([tabindex="-1"])',
      ),
    ).filter((control) => !control.closest('[role="menu"], [role="dialog"]'));
    if (controls.length === 0) return;
    const current = controls.indexOf(document.activeElement as HTMLElement);
    const next = event.key === "Home"
      ? 0
      : event.key === "End"
        ? controls.length - 1
        : event.key === "ArrowRight"
          ? (current + 1 + controls.length) % controls.length
          : (current - 1 + controls.length) % controls.length;
    event.preventDefault();
    controls[next]?.focus();
  };

  return (
    <div className="border-b border-gray-300 bg-gray-50">
      <div
        className="flex h-[34px] items-center gap-1 px-2"
        data-testid="toolbar-main"
        data-layout-mode={layoutMode}
        role="toolbar"
        aria-label={t("toolbar.main")}
        onKeyDown={handleToolbarKeyDown}
      >
        <div
          ref={toolbarContentRef}
          className="flex min-w-0 flex-1 items-center gap-1"
          data-testid="toolbar-content"
        >
          <div className="flex items-center" role="group" aria-label={t("toolbar.group.historyClipboard")}>
            <ToolbarHistoryClipboardSection
              commands={commands}
              compact={compact}
              condensed={condensed}
              viewModel={toolbar.historyClipboard}
            />
          </div>
          <div className="flex items-center" role="group" aria-label={t("toolbar.group.numberFont")}>
            <ToolbarNumberFontSection
              compact={compact}
              condensed={condensed}
              formatting={formatting}
            />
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
        </div>
        <ToolButton
          className="shrink-0"
          title={`${t("commandFinder.open")} (Alt+/)`}
          onClick={() => runCommand("command-finder")}
        >
          <SearchIcon />
        </ToolButton>
      </div>
    </div>
  );
}
