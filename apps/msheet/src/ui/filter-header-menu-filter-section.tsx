import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionOperatorKey,
  FilterMenuConditionRelation,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";
import { SectionLabel } from "./filter-header-menu-controls";
import { FilterHeaderMenuColorFilterRow } from "./filter-header-menu-color-filter-row";
import { FilterHeaderMenuConditionSection } from "./filter-header-menu-condition-section";
import { FilterHeaderMenuFooter } from "./filter-header-menu-footer";
import { FilterHeaderMenuValuesSection } from "./filter-header-menu-values-section";
import { useUiStrings } from "./ui-i18n";

interface FilterHeaderMenuFilterSectionProps {
  activeCriterion: WorksheetFilterCriterion | undefined;
  autoApply: boolean;
  canApply: boolean;
  canClear: boolean;
  columnLabel: string;
  columnValueType: FilterColumnValueType;
  conditionOperators: FilterMenuConditionOperator[];
  filterColorOptions: FilterHeaderColorOption[];
  filteredOptions: FilterHeaderOption[];
  firstCondition: FilterMenuConditionDraft;
  firstConditionReady: boolean;
  menuDismissTick: number;
  optionsCount: number;
  ownerId: string;
  relation: FilterMenuConditionRelation;
  search: string;
  secondCondition: FilterMenuConditionDraft;
  selectedFilterColorKey: string;
  selectedKeys: ReadonlySet<string>;
  suggestionLabels: string[];
  conditionOperatorNeedsValue: (operator: FilterMenuConditionOperatorKey) => boolean;
  getDefaultConditionValueOperator: () => FilterMenuConditionOperator;
  onApply: () => void;
  onAutoApplyChange: (autoApply: boolean) => void;
  onClear: () => void;
  onRelationChange: (relation: FilterMenuConditionRelation) => void;
  onSearchChange: (search: string) => void;
  onSelectFilterColor: (key: string) => void;
  onToggleAllVisible: (checked: boolean) => void;
  onToggleOption: (key: string, checked: boolean) => void;
  onUpdateCondition: (index: 0 | 1, nextDraft: FilterMenuConditionDraft) => void;
}

export function FilterHeaderMenuFilterSection({
  activeCriterion,
  autoApply,
  canApply,
  canClear,
  columnLabel,
  columnValueType,
  conditionOperators,
  filterColorOptions,
  filteredOptions,
  firstCondition,
  firstConditionReady,
  menuDismissTick,
  optionsCount,
  ownerId,
  relation,
  search,
  secondCondition,
  selectedFilterColorKey,
  selectedKeys,
  suggestionLabels,
  conditionOperatorNeedsValue,
  getDefaultConditionValueOperator,
  onApply,
  onAutoApplyChange,
  onClear,
  onRelationChange,
  onSearchChange,
  onSelectFilterColor,
  onToggleAllVisible,
  onToggleOption,
  onUpdateCondition,
}: FilterHeaderMenuFilterSectionProps) {
  const { t } = useUiStrings();

  return (
    <section className="space-y-2.5">
      <SectionLabel>{t("filterMenu.filterSection")}</SectionLabel>

      <FilterHeaderMenuColorFilterRow
        ownerId={ownerId}
        menuDismissTick={menuDismissTick}
        filterColorOptions={filterColorOptions}
        activeCriterion={activeCriterion}
        selectedFilterColorKey={selectedFilterColorKey}
        onSelectFilterColor={onSelectFilterColor}
      />

      <FilterHeaderMenuConditionSection
        columnLabel={columnLabel}
        columnValueType={columnValueType}
        conditionOperators={conditionOperators}
        firstCondition={firstCondition}
        secondCondition={secondCondition}
        firstConditionReady={firstConditionReady}
        relation={relation}
        suggestionLabels={suggestionLabels}
        conditionOperatorNeedsValue={conditionOperatorNeedsValue}
        getDefaultConditionValueOperator={getDefaultConditionValueOperator}
        onUpdateCondition={onUpdateCondition}
        onRelationChange={onRelationChange}
      />

      <FilterHeaderMenuValuesSection
        columnLabel={columnLabel}
        search={search}
        filteredOptions={filteredOptions}
        selectedKeys={selectedKeys}
        onSearchChange={onSearchChange}
        onToggleAllVisible={onToggleAllVisible}
        onToggleOption={onToggleOption}
      />

      <FilterHeaderMenuFooter
        columnLabel={columnLabel}
        autoApply={autoApply}
        selectedCount={selectedKeys.size}
        totalCount={optionsCount}
        canApply={canApply}
        canClear={canClear}
        onAutoApplyChange={onAutoApplyChange}
        onApply={onApply}
        onClear={onClear}
      />
    </section>
  );
}
