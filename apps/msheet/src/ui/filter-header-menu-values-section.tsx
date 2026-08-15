import type { FilterHeaderOption } from "./spreadsheet-ui-session";
import { FilterValueChecklist } from "./filter-value-checklist";
import { useUiStrings } from "./ui-i18n";

interface FilterHeaderMenuValuesSectionProps {
  columnLabel: string;
  search: string;
  filteredOptions: FilterHeaderOption[];
  selectedKeys: ReadonlySet<string>;
  onSearchChange: (search: string) => void;
  onToggleAllVisible: (checked: boolean) => void;
  onToggleOption: (key: string, checked: boolean) => void;
}

export function FilterHeaderMenuValuesSection({
  columnLabel,
  search,
  filteredOptions,
  selectedKeys,
  onSearchChange,
  onToggleAllVisible,
  onToggleOption,
}: FilterHeaderMenuValuesSectionProps) {
  const { t } = useUiStrings();
  return (
    <FilterValueChecklist
      ariaLabel={t("filterMenu.searchLabel", { label: columnLabel })}
      filteredOptions={filteredOptions}
      noMatchesLabel={t("filterMenu.noMatches")}
      search={search}
      searchInputType="text"
      searchPlaceholder={t("filterMenu.searchPlaceholder")}
      selectAllLabel={t("filterMenu.selectAllCheckbox")}
      selectedKeys={selectedKeys}
      selectSearchOnMount
      testIds={{
        search: "filter-header-menu-search",
        selectAll: "filter-header-menu-select-all-checkbox",
        option: (index) => `filter-header-menu-option-${index}`,
      }}
      onSearchChange={onSearchChange}
      onToggleAllVisible={onToggleAllVisible}
      onToggleOption={onToggleOption}
    />
  );
}
