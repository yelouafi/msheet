import { ToolbarActionsSection } from "./toolbar-actions-section";
import { ToolbarAlignmentSection } from "./toolbar-alignment-section";
import { ToolbarHistoryClipboardSection } from "./toolbar-history-clipboard-section";
import { ToolbarNumberFontSection } from "./toolbar-number-font-section";
import { ToolbarTextStyleSection } from "./toolbar-text-style-section";
import { useToolbarBorderStoreBridge } from "./use-toolbar-border-store-bridge";
import { useToolbarClearStoreBridge } from "./use-toolbar-clear-store-bridge";
import { useToolbarFilterStoreBridge } from "./use-toolbar-filter-store-bridge";
import { useToolbarFormattingStoreBridge } from "./use-toolbar-formatting-store-bridge";
import { useToolbarFreezePaneStoreBridge } from "./use-toolbar-freeze-pane-store-bridge";
import { useToolbarHistoryClipboardStoreBridge } from "./use-toolbar-history-clipboard-store-bridge";
import { useToolbarMergeStoreBridge } from "./use-toolbar-merge-store-bridge";
import { useToolbarSettingsStoreBridge } from "./use-toolbar-settings-store-bridge";
import { useToolbarTableStoreBridge } from "./use-toolbar-table-store-bridge";

interface ToolbarProps {
  conditionalFormatPanelOpen: boolean;
  onCreateTable: () => void;
  onFind: () => void;
  onToggleConditionalFormatPanel: () => void;
}

export function Toolbar({
  conditionalFormatPanelOpen,
  onCreateTable,
  onFind,
  onToggleConditionalFormatPanel,
}: ToolbarProps) {
  const historyClipboard = useToolbarHistoryClipboardStoreBridge();
  const { isEditing } = historyClipboard.viewModel;
  const formatting = useToolbarFormattingStoreBridge();
  const border = useToolbarBorderStoreBridge();
  const merge = useToolbarMergeStoreBridge();
  const filter = useToolbarFilterStoreBridge();
  const freeze = useToolbarFreezePaneStoreBridge();
  const clear = useToolbarClearStoreBridge();
  const settings = useToolbarSettingsStoreBridge();
  const table = useToolbarTableStoreBridge();

  return (
    <div className="border-b border-gray-300 bg-gray-50">
      <div
        className="flex h-[34px] items-center gap-1 px-2"
        data-testid="toolbar-main"
      >
        <ToolbarHistoryClipboardSection
          model={historyClipboard}
        />
        <ToolbarNumberFontSection formatting={formatting} />
        <ToolbarTextStyleSection
          border={border}
          conditionalFormatPanelOpen={conditionalFormatPanelOpen}
          disabled={isEditing}
          formatting={formatting}
          onToggleConditionalFormatPanel={onToggleConditionalFormatPanel}
        />
        <ToolbarAlignmentSection formatting={formatting} />
        <ToolbarActionsSection
          clear={clear}
          disabled={isEditing}
          filter={filter}
          freeze={freeze}
          merge={merge}
          onCreateTable={onCreateTable}
          onFind={onFind}
          settings={settings}
          table={table}
        />
      </div>
    </div>
  );
}
