import { ToolbarActionsSection } from "./toolbar-actions-section";
import { ToolbarAlignmentSection } from "./toolbar-alignment-section";
import { ToolbarHistoryClipboardSection } from "./toolbar-history-clipboard-section";
import { ToolbarNumberFontSection } from "./toolbar-number-font-section";
import { ToolbarTextStyleSection } from "./toolbar-text-style-section";
import { useToolbarActionsModel } from "./use-toolbar-actions-model";
import { useToolbarFormattingModel } from "./use-toolbar-formatting-model";
import { useToolbarHistoryClipboardModel } from "./use-toolbar-history-clipboard-model";
import { ToolbarCompactActionsSection } from "./toolbar-compact-actions-section";
import { useEffect, useState } from "react";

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
  const [compact, setCompact] = useState(false);

  useEffect(() => {
    if (typeof window.matchMedia !== "function") return undefined;
    const query = window.matchMedia("(max-width: 1100px)");
    const update = () => setCompact(query.matches);
    update();
    query.addEventListener("change", update);
    return () => query.removeEventListener("change", update);
  }, []);

  return (
    <div className="border-b border-gray-300 bg-gray-50">
      <div
        className="flex h-[34px] items-center gap-1 px-2"
        data-testid="toolbar-main"
      >
        <ToolbarHistoryClipboardSection
          compact={compact}
          model={historyClipboard}
        />
        <ToolbarNumberFontSection compact={compact} formatting={formatting} />
        <ToolbarTextStyleSection
          compact={compact}
          conditionalFormatPanelOpen={conditionalFormatPanelOpen}
          disabled={isEditing}
          formatting={formatting}
          onToggleConditionalFormatPanel={onToggleConditionalFormatPanel}
        />
        {!compact ? <ToolbarAlignmentSection formatting={formatting} /> : null}
        {compact ? (
          <ToolbarCompactActionsSection
            model={actions}
            formatting={formatting}
            conditionalFormatPanelOpen={conditionalFormatPanelOpen}
            onCreateTable={onCreateTable}
            onFind={onFind}
            onInsertChart={onInsertChart}
            onInsertPivotTable={onInsertPivotTable}
            onToggleConditionalFormatPanel={onToggleConditionalFormatPanel}
          />
        ) : (
          <ToolbarActionsSection
            model={actions}
            onCreateTable={onCreateTable}
            onFind={onFind}
            onInsertChart={onInsertChart}
            onInsertPivotTable={onInsertPivotTable}
          />
        )}
      </div>
    </div>
  );
}
