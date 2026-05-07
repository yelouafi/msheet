import { useMemo } from "react";
import type {
  FilterHeaderColorOption,
  WorksheetColorTarget,
  WorksheetFilterSort,
} from "./spreadsheet-ui-session";
import {
  SortAscendingIcon,
  SortDescendingIcon,
} from "./icons";
import {
  SectionLabel,
  SortButton,
} from "./filter-header-menu-controls";
import { FilterHeaderColorFieldMenu } from "./filter-header-menu-color-submenus";
import {
  getColorTargetLabel,
  groupColorOptions,
} from "./filter-header-menu-utils";
import { useUiStrings } from "./ui-i18n";

interface FilterHeaderMenuSortSectionProps {
  ownerId: string;
  menuDismissTick: number;
  sortColorOptions: FilterHeaderColorOption[];
  activeSort?: WorksheetFilterSort;
  onSortAscending: () => boolean;
  onSortDescending: () => boolean;
  onSortByColor: (target: WorksheetColorTarget, color?: string) => boolean;
  onCloseAndRestoreFocus: () => void;
}

export function FilterHeaderMenuSortSection({
  ownerId,
  menuDismissTick,
  sortColorOptions,
  activeSort,
  onSortAscending,
  onSortDescending,
  onSortByColor,
  onCloseAndRestoreFocus,
}: FilterHeaderMenuSortSectionProps) {
  const { t } = useUiStrings();
  const sortColorGroups = useMemo(() => groupColorOptions(sortColorOptions), [sortColorOptions]);
  const selectedSortColorOption = useMemo(
    () => activeSort?.kind === "color"
      ? sortColorOptions.find((option) =>
          option.target === activeSort.target
          && option.color.toLowerCase() === (activeSort.color ?? "").toLowerCase())
      : undefined,
    [activeSort, sortColorOptions],
  );
  const appliedSortColorTarget = activeSort?.kind === "color"
    ? activeSort.target
    : undefined;
  const displaySortColorTarget = selectedSortColorOption?.target ?? appliedSortColorTarget;
  const sortColorTriggerLabel = displaySortColorTarget
    ? getColorTargetLabel(t, displaySortColorTarget)
    : t("common.none");
  const sortColorTriggerDisabled = sortColorOptions.length === 0;

  return (
    <section className="space-y-2">
      <SectionLabel>{t("filterMenu.sortSection")}</SectionLabel>
      <div className="grid grid-cols-2 gap-2">
        <SortButton
          active={activeSort?.kind === "value" && activeSort.order === "asc"}
          testId="filter-header-menu-sort-ascending"
          icon={<SortAscendingIcon />}
          label={t("filterMenu.sortAscending")}
          onClick={() => {
            if (onSortAscending()) {
              onCloseAndRestoreFocus();
            }
          }}
        />
        <SortButton
          active={activeSort?.kind === "value" && activeSort.order === "desc"}
          testId="filter-header-menu-sort-descending"
          icon={<SortDescendingIcon />}
          label={t("filterMenu.sortDescending")}
          onClick={() => {
            if (onSortDescending()) {
              onCloseAndRestoreFocus();
            }
          }}
        />
      </div>
      <div className="grid grid-cols-[78px_minmax(0,1fr)] items-center gap-2">
        <label className="text-[11px] font-medium text-gray-700">{t("filterMenu.byColor")}</label>
        <FilterHeaderColorFieldMenu
          ariaLabelKey="filterMenu.sortByColorOption"
          closeSignal={menuDismissTick}
          colorGroups={sortColorGroups}
          disabled={sortColorTriggerDisabled}
          displayTarget={displaySortColorTarget}
          menuLabel={t("filterMenu.sortColorChoices")}
          menuTestId="filter-header-menu-sort-color-menu"
          ownerId={ownerId}
          selectedOptionKey={selectedSortColorOption?.key}
          targetCloseSignal={`${selectedSortColorOption?.key ?? ""}:${menuDismissTick}`}
          targetMenuTestIdPrefix="filter-header-menu-sort-color-target"
          targetTriggerTestIdPrefix="filter-header-menu-sort-color-target"
          triggerTestId="filter-header-menu-sort-color"
          valueLabel={sortColorTriggerLabel}
          optionTestIdPrefix="filter-header-menu-sort-color-option"
          onSelectColor={(target, option, close) => {
            if (onSortByColor(target, option.color)) {
              close();
              onCloseAndRestoreFocus();
            }
          }}
        />
      </div>
    </section>
  );
}
