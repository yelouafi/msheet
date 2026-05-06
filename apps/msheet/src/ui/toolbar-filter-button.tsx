import {
  ClearFilterIcon,
  FilterIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";

interface FilterToolbarButtonProps {
  disabled: boolean;
  active: boolean;
  canCreateFilter: boolean;
  canClearFilters: boolean;
  onCreateFilter: () => boolean;
  onClearFilters: () => boolean;
}

export function FilterToolbarButton({
  disabled,
  active,
  canCreateFilter,
  canClearFilters,
  onCreateFilter,
  onClearFilters,
}: FilterToolbarButtonProps) {
  const { t } = useUiStrings();
  const canToggle = !disabled && (canClearFilters || canCreateFilter);
  const title = canClearFilters ? t("contextMenu.clearFilter") : t("contextMenu.createFilter");

  return (
    <button
      type="button"
      data-testid="toolbar-filter-toggle"
      className={`flex h-[28px] min-w-[30px] items-center justify-center rounded-md px-2 text-[13px] transition-colors ${
        canToggle
          ? active
            ? "bg-blue-100 text-blue-900 hover:bg-blue-200 active:bg-blue-300"
            : "text-gray-700 hover:bg-gray-200 active:bg-gray-300"
          : "cursor-not-allowed text-gray-400"
      }`}
      onClick={() => {
        if (!canToggle) return;
        if (canClearFilters) {
          onClearFilters();
          return;
        }
        onCreateFilter();
      }}
      title={title}
      aria-label={title}
      disabled={!canToggle}
    >
      {canClearFilters ? <ClearFilterIcon /> : <FilterIcon />}
    </button>
  );
}
