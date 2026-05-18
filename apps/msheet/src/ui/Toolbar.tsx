import { ToolbarActionsSection } from "./toolbar-actions-section";
import { ToolbarAlignmentSection } from "./toolbar-alignment-section";
import { ToolbarHistoryClipboardSection } from "./toolbar-history-clipboard-section";
import { ToolbarNumberFontSection } from "./toolbar-number-font-section";
import { ToolbarTextStyleSection } from "./toolbar-text-style-section";
import { useToolbarActionsStoreBridge } from "./use-toolbar-actions-store-bridge";
import { useToolbarBorderStoreBridge } from "./use-toolbar-border-store-bridge";
import { useToolbarFormattingStoreBridge } from "./use-toolbar-formatting-store-bridge";
import { useToolbarHistoryClipboardStoreBridge } from "./use-toolbar-history-clipboard-store-bridge";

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
  const actions = useToolbarActionsStoreBridge();
  const formatting = useToolbarFormattingStoreBridge();
  const border = useToolbarBorderStoreBridge();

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
          model={actions}
          onCreateTable={onCreateTable}
          onFind={onFind}
        />
      </div>
    </div>
  );
}
