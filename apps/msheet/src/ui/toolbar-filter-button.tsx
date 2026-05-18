import {
  ClearFilterIcon,
  FilterIcon,
} from "./icons";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";
import type { ToolbarFilterStoreBridge } from "./use-toolbar-actions-store-bridge";

interface FilterToolbarButtonProps {
  filter: ToolbarFilterStoreBridge;
}

const FILTER_PRIMARY_TITLE_KEYS: Record<ToolbarFilterStoreBridge["primary"]["state"], UiMessageKey> = {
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
