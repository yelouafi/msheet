import { useMemo } from "react";
import type {
  FilterHeaderColorOption,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";
import { FilterHeaderColorFieldMenu } from "./filter-header-menu-color-submenus";
import {
  getColorTargetLabel,
  groupColorOptions,
} from "./filter-header-menu-utils";
import { useUiStrings } from "./ui-i18n";

interface FilterHeaderMenuColorFilterRowProps {
  ownerId: string;
  menuDismissTick: number;
  filterColorOptions: FilterHeaderColorOption[];
  activeCriterion?: WorksheetFilterCriterion;
  selectedFilterColorKey: string;
  onSelectFilterColor: (key: string) => void;
}

export function FilterHeaderMenuColorFilterRow({
  ownerId,
  menuDismissTick,
  filterColorOptions,
  activeCriterion,
  selectedFilterColorKey,
  onSelectFilterColor,
}: FilterHeaderMenuColorFilterRowProps) {
  const { t } = useUiStrings();
  const filterColorGroups = useMemo(() => groupColorOptions(filterColorOptions), [filterColorOptions]);
  const selectedFilterColorOption = useMemo(
    () => filterColorOptions.find((option) => option.key === selectedFilterColorKey),
    [filterColorOptions, selectedFilterColorKey],
  );
  const appliedFilterColorTarget = activeCriterion?.type === "color"
    ? activeCriterion.target
    : undefined;
  const displayFilterColorTarget = selectedFilterColorOption?.target ?? appliedFilterColorTarget;
  const filterColorTriggerLabel = displayFilterColorTarget
    ? getColorTargetLabel(t, displayFilterColorTarget)
    : t("common.none");
  const filterColorTriggerDisabled = filterColorOptions.length === 0 && !displayFilterColorTarget;

  return (
    <div className="grid grid-cols-[78px_minmax(0,1fr)] items-center gap-2">
      <label className="text-[11px] font-medium text-gray-700">{t("filterMenu.byColor")}</label>
      <FilterHeaderColorFieldMenu
        ariaLabelKey="filterMenu.filterByColorOption"
        closeSignal={`${selectedFilterColorKey}:${menuDismissTick}`}
        colorGroups={filterColorGroups}
        disabled={filterColorTriggerDisabled}
        displayTarget={displayFilterColorTarget}
        highlightSelectedTarget
        menuLabel={t("filterMenu.filterColorChoices")}
        menuTestId="filter-header-menu-filter-color-menu"
        ownerId={ownerId}
        selectedOptionKey={selectedFilterColorKey}
        targetCloseSignal={`${selectedFilterColorKey}:${menuDismissTick}`}
        targetMenuTestIdPrefix="filter-header-menu-filter-color-target"
        targetTriggerTestIdPrefix="filter-header-menu-filter-color-target"
        triggerTestId="filter-header-menu-filter-color"
        valueLabel={filterColorTriggerLabel}
        optionTestIdPrefix="filter-header-menu-filter-color-option"
        onSelectColor={(_target, option, close) => {
          onSelectFilterColor(option.key);
          close();
        }}
      />
    </div>
  );
}
