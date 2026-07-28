import { ToolbarActionsSection } from "./toolbar-actions-section";
import { ToolbarAlignmentSection } from "./toolbar-alignment-section";
import { ToolbarHistoryClipboardSection } from "./toolbar-history-clipboard-section";
import { ToolbarNumberFontSection } from "./toolbar-number-font-section";
import { ToolbarTextStyleSection } from "./toolbar-text-style-section";
import { useToolbarActionsModel } from "./use-toolbar-actions-model";
import { useToolbarFormattingModel } from "./use-toolbar-formatting-model";
import { useToolbarHistoryClipboardModel } from "./use-toolbar-history-clipboard-model";

interface ToolbarProps {
  conditionalFormatPanelOpen: boolean;
  onCreateTable: () => void;
  onFind: () => void;
  onInsertChart: () => void;
  onInsertPivotTable: () => void;
  onToggleConditionalFormatPanel: () => void;
}

export function Toolbar({
  conditionalFormatPanelOpen,
  onCreateTable,
  onFind,
  onInsertChart,
  onInsertPivotTable,
  onToggleConditionalFormatPanel,
}: ToolbarProps) {
  const historyClipboard = useToolbarHistoryClipboardModel();
  const { isEditing } = historyClipboard.viewModel;
  const actions = useToolbarActionsModel();
  const formatting = useToolbarFormattingModel();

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
          onInsertChart={onInsertChart}
          onInsertPivotTable={onInsertPivotTable}
        />
      </div>
    </div>
  );
}
