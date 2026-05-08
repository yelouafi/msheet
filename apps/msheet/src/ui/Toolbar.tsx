import { ToolbarActionsSection } from "./toolbar-actions-section";
import { ToolbarAlignmentSection } from "./toolbar-alignment-section";
import { ToolbarHistoryClipboardSection } from "./toolbar-history-clipboard-section";
import { ToolbarNumberFontSection } from "./toolbar-number-font-section";
import { ToolbarTableSection } from "./toolbar-table-section";
import { ToolbarTextStyleSection } from "./toolbar-text-style-section";
import { useToolbarClipboardCommands } from "./use-toolbar-clipboard-commands";
import { useToolbarBorderStoreBridge } from "./use-toolbar-border-store-bridge";
import { useToolbarClearStoreBridge } from "./use-toolbar-clear-store-bridge";
import { useToolbarClipboardStoreBridge } from "./use-toolbar-clipboard-store-bridge";
import { useToolbarEditingStoreBridge } from "./use-toolbar-editing-store-bridge";
import { useToolbarFilterStoreBridge } from "./use-toolbar-filter-store-bridge";
import { useToolbarFormattingStoreBridge } from "./use-toolbar-formatting-store-bridge";
import { useToolbarHistoryStoreBridge } from "./use-toolbar-history-store-bridge";
import { useToolbarMergeStoreBridge } from "./use-toolbar-merge-store-bridge";
import { useToolbarSettingsStoreBridge } from "./use-toolbar-settings-store-bridge";
import { useToolbarTableStoreBridge } from "./use-toolbar-table-store-bridge";

interface ToolbarProps {
  conditionalFormatPanelOpen: boolean;
  onCreateTable: () => void;
  onToggleConditionalFormatPanel: () => void;
}

export function Toolbar({
  conditionalFormatPanelOpen,
  onCreateTable,
  onToggleConditionalFormatPanel,
}: ToolbarProps) {
  const { isEditing } = useToolbarEditingStoreBridge();
  const history = useToolbarHistoryStoreBridge();
  const clipboard = useToolbarClipboardStoreBridge();
  const formatting = useToolbarFormattingStoreBridge();
  const border = useToolbarBorderStoreBridge();
  const merge = useToolbarMergeStoreBridge();
  const filter = useToolbarFilterStoreBridge();
  const clear = useToolbarClearStoreBridge();
  const settings = useToolbarSettingsStoreBridge();
  const table = useToolbarTableStoreBridge();
  const clipboardCommands = useToolbarClipboardCommands();

  return (
    <div className="border-b border-gray-300 bg-gray-50">
      <div
        className="flex h-[34px] items-center gap-1 px-2"
        data-testid="toolbar-main"
      >
        <ToolbarHistoryClipboardSection
          clipboard={clipboard}
          disabled={isEditing}
          history={history}
          onCopy={clipboardCommands.onCopy}
          onCut={clipboardCommands.onCut}
          onPaste={clipboardCommands.onPaste}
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
          merge={merge}
          onCreateTable={onCreateTable}
          settings={settings}
        />
      </div>
      {table.activeTable ? (
        <div
          className="flex h-[34px] items-center overflow-x-auto border-t border-green-200 bg-green-50/80 px-2"
          data-testid="toolbar-table-context"
        >
          <ToolbarTableSection disabled={isEditing} table={table} />
        </div>
      ) : null}
    </div>
  );
}
