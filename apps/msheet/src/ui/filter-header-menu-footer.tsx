import { useUiStrings } from "./ui-i18n";

interface FilterHeaderMenuFooterProps {
  columnLabel: string;
  autoApply: boolean;
  selectedCount: number;
  totalCount: number;
  canApply: boolean;
  canClear: boolean;
  onAutoApplyChange: (autoApply: boolean) => void;
  onApply: () => void;
  onClear: () => void;
}

export function FilterHeaderMenuFooter({
  columnLabel,
  autoApply,
  selectedCount,
  totalCount,
  canApply,
  canClear,
  onAutoApplyChange,
  onApply,
  onClear,
}: FilterHeaderMenuFooterProps) {
  const { t } = useUiStrings();
  const selectionSummary = t("filterMenu.selectionSummary", {
    selected: selectedCount,
    total: totalCount,
  });

  return (
    <>
      <div className="flex items-center justify-between gap-2 pt-0.5">
        <label className="inline-flex cursor-pointer items-center gap-1.5 text-[12px] font-medium text-gray-800">
          <input
            type="checkbox"
            data-testid="filter-header-menu-auto-apply"
            aria-label={t("filterMenu.autoApplyLabel", { label: columnLabel })}
            checked={autoApply}
            onChange={(event) => onAutoApplyChange(event.target.checked)}
            className="h-3.5 w-3.5 rounded border-gray-300 accent-blue-600"
          />
          <span>{t("filterMenu.autoApply")}</span>
        </label>
        <div className="text-[11px] text-gray-500">{selectionSummary}</div>
      </div>

      <div className="grid grid-cols-2 gap-2.5">
        <button
          type="button"
          data-testid="filter-header-menu-apply"
          disabled={!canApply}
          className={`h-[30px] rounded-md px-2 text-[12px] font-medium transition ${
            canApply
              ? "bg-blue-600 text-white hover:bg-blue-700"
              : "cursor-not-allowed bg-gray-100 text-gray-400"
          }`}
          onClick={onApply}
        >
          {t("filterMenu.applyFilter")}
        </button>
        <button
          type="button"
          data-testid="filter-header-menu-clear-filter"
          disabled={!canClear}
          className={`h-[30px] rounded-md border px-2 text-[12px] font-medium transition ${
            canClear
              ? "border-gray-300 bg-white text-gray-800 hover:bg-gray-50"
              : "cursor-not-allowed border-gray-200 bg-gray-100 text-gray-400"
          }`}
          onClick={onClear}
        >
          {t("filterMenu.clearFilter")}
        </button>
      </div>
    </>
  );
}
