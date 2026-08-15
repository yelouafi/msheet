import {
  ClearFilterIcon,
  FilterIcon,
} from "./icons";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import type { ToolbarFilterModel } from "./use-toolbar-actions-model";
import { getSpreadsheetSemanticCommandId } from "./spreadsheet-command-ids";

interface FilterToolbarButtonProps {
  filter: ToolbarFilterModel;
}

const FILTER_PRIMARY_TITLE_KEYS: Record<ToolbarFilterModel["primary"]["state"], UiMessageKey> = {
  clearFilter: "contextMenu.clearFilter",
  createFilter: "contextMenu.createFilter",
  editingUnavailable: "toolbar.filterUnavailableWhileEditing",
  unavailable: "contextMenu.createFilter",
};

export function FilterToolbarButton({ filter }: FilterToolbarButtonProps) {
  const { t } = useUiStrings();
  const title = t(FILTER_PRIMARY_TITLE_KEYS[filter.primary.state]);

  return (
    <button
      type="button"
      data-command-id={getSpreadsheetSemanticCommandId(filter.primary.command)}
      data-testid="toolbar-filter-toggle"
      className={`flex h-[28px] min-w-[30px] items-center justify-center rounded-md px-2 text-[13px] transition-colors ${
        filter.primary.enabled
          ? filter.primary.active
            ? "bg-blue-100 text-blue-900 hover:bg-blue-200 active:bg-blue-300"
            : "text-gray-700 hover:bg-gray-200 active:bg-gray-300"
          : "cursor-not-allowed text-gray-400"
      }`}
      onClick={() => {
        if (!filter.primary.enabled) return;
        filter.dispatchCommand(filter.primary.command);
      }}
      title={title}
      aria-label={title}
      disabled={!filter.primary.enabled}
    >
      {filter.primary.active ? <ClearFilterIcon /> : <FilterIcon />}
    </button>
  );
}
