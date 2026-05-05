import { useMemo } from "react";
import type {
  FilterHeaderColorOption,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterSort,
} from "./spreadsheet-ui-session";
import {
  CheckIcon,
  SortAscendingIcon,
  SortDescendingIcon,
} from "./icons";
import { MenuSubmenu } from "./MenuSubmenu";
import {
  ColorChoiceSwatch,
  ColorFieldTrigger,
  ColorTargetRow,
  SectionLabel,
  SortButton,
} from "./filter-header-menu-controls";
import {
  getColorTargetLabel,
  groupColorOptions,
  sanitizeTestIdPart,
} from "./filter-header-menu-utils";
import { useUiStrings } from "./ui-i18n";

export function FilterHeaderMenuSortSection({
  ownerId,
  menuDismissTick,
  sortColorOptions,
  activeSort,
  onSortAscending,
  onSortDescending,
  onSortByColor,
  onCloseAndRestoreFocus,
}: {
  ownerId: string;
  menuDismissTick: number;
  sortColorOptions: FilterHeaderColorOption[];
  activeSort?: WorksheetFilterSort;
  onSortAscending: () => boolean;
  onSortDescending: () => boolean;
  onSortByColor: (target: WorksheetColorTarget, color?: string) => boolean;
  onCloseAndRestoreFocus: () => void;
}) {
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
        <MenuSubmenu
          ownerId={ownerId}
          triggerTestId="filter-header-menu-sort-color"
          menuTestId="filter-header-menu-sort-color-menu"
          menuLabel={t("filterMenu.sortColorChoices")}
          disabled={sortColorTriggerDisabled}
          placement="bottom"
          width={168}
          closeSignal={menuDismissTick}
          triggerClassName="w-full text-left"
          menuClassName="fixed z-[73] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
          triggerContent={(
            <ColorFieldTrigger
              valueLabel={sortColorTriggerLabel}
              disabled={sortColorTriggerDisabled}
            />
          )}
        >
          <>
            {(["bgColor", "textColor"] as const).map((target) => (
              <MenuSubmenu
                key={target}
                ownerId={ownerId}
                triggerTestId={`filter-header-menu-sort-color-target-${target}`}
                menuTestId={`filter-header-menu-sort-color-target-${target}-menu`}
                menuLabel={target === "bgColor" ? t("filterMenu.cellColorChoices") : t("filterMenu.textColorChoices")}
                disabled={sortColorGroups[target].length === 0}
                width={136}
                triggerRole="menuitem"
                closeSignal={`${selectedSortColorOption?.key ?? ""}:${menuDismissTick}`}
                triggerClassName={`flex w-full items-center rounded px-2 py-1.5 text-left text-[13px] ${
                  sortColorGroups[target].length === 0
                    ? "cursor-not-allowed text-gray-400"
                    : "text-gray-700 hover:bg-gray-100"
                } whitespace-nowrap`}
                menuClassName="fixed z-[74] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
                triggerContent={(
                  <ColorTargetRow
                    label={getColorTargetLabel(t, target)}
                    selected={displaySortColorTarget === target}
                    disabled={sortColorGroups[target].length === 0}
                  />
                )}
              >
                {({ close }) => (
                  <>
                    {sortColorGroups[target].map((option) => (
                      <ColorMenuOptionButton
                        key={option.key}
                        option={option}
                        target={target}
                        selected={selectedSortColorOption?.key === option.key}
                        ariaLabel={t("filterMenu.sortByColorOption", {
                          kind: getColorTargetLabel(t, target).toLowerCase(),
                          color: option.color.toUpperCase(),
                        })}
                        testIdPrefix="filter-header-menu-sort-color-option"
                        onClick={() => {
                          if (onSortByColor(target, option.color)) {
                            close();
                            onCloseAndRestoreFocus();
                          }
                        }}
                      />
                    ))}
                  </>
                )}
              </MenuSubmenu>
            ))}
          </>
        </MenuSubmenu>
      </div>
    </section>
  );
}

export function FilterHeaderMenuColorFilterRow({
  ownerId,
  menuDismissTick,
  filterColorOptions,
  activeCriterion,
  selectedFilterColorKey,
  onSelectFilterColor,
}: {
  ownerId: string;
  menuDismissTick: number;
  filterColorOptions: FilterHeaderColorOption[];
  activeCriterion?: WorksheetFilterCriterion;
  selectedFilterColorKey: string;
  onSelectFilterColor: (key: string) => void;
}) {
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
      <MenuSubmenu
        ownerId={ownerId}
        triggerTestId="filter-header-menu-filter-color"
        menuTestId="filter-header-menu-filter-color-menu"
        menuLabel={t("filterMenu.filterColorChoices")}
        disabled={filterColorTriggerDisabled}
        placement="bottom"
        width={168}
        closeSignal={`${selectedFilterColorKey}:${menuDismissTick}`}
        triggerClassName="w-full text-left"
        menuClassName="fixed z-[73] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
        triggerContent={(
          <ColorFieldTrigger
            valueLabel={filterColorTriggerLabel}
            disabled={filterColorTriggerDisabled}
          />
        )}
      >
        <>
          {(["bgColor", "textColor"] as const).map((target) => (
            <MenuSubmenu
              key={target}
              ownerId={ownerId}
              triggerTestId={`filter-header-menu-filter-color-target-${target}`}
              menuTestId={`filter-header-menu-filter-color-target-${target}-menu`}
              menuLabel={target === "bgColor" ? t("filterMenu.cellColorChoices") : t("filterMenu.textColorChoices")}
              disabled={filterColorGroups[target].length === 0}
              width={136}
              triggerRole="menuitem"
              closeSignal={`${selectedFilterColorKey}:${menuDismissTick}`}
              triggerClassName={`flex w-full items-center rounded px-2 py-1.5 text-left text-[13px] ${
                filterColorGroups[target].length === 0
                  ? "cursor-not-allowed text-gray-400"
                  : displayFilterColorTarget === target
                    ? "bg-gray-100 text-gray-800"
                    : "text-gray-700 hover:bg-gray-100"
              } whitespace-nowrap`}
              menuClassName="fixed z-[74] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
              triggerContent={(
                <ColorTargetRow
                  label={getColorTargetLabel(t, target)}
                  selected={displayFilterColorTarget === target}
                  disabled={filterColorGroups[target].length === 0}
                />
              )}
            >
              {({ close }) => (
                <>
                  {filterColorGroups[target].map((option) => (
                    <ColorMenuOptionButton
                      key={option.key}
                      option={option}
                      target={target}
                      selected={selectedFilterColorKey === option.key}
                      ariaLabel={t("filterMenu.filterByColorOption", {
                        kind: getColorTargetLabel(t, target).toLowerCase(),
                        color: option.color.toUpperCase(),
                      })}
                      testIdPrefix="filter-header-menu-filter-color-option"
                      onClick={() => {
                        onSelectFilterColor(option.key);
                        close();
                      }}
                    />
                  ))}
                </>
              )}
            </MenuSubmenu>
          ))}
        </>
      </MenuSubmenu>
    </div>
  );
}

function ColorMenuOptionButton({
  option,
  target,
  selected,
  ariaLabel,
  testIdPrefix,
  onClick,
}: {
  option: FilterHeaderColorOption;
  target: WorksheetColorTarget;
  selected: boolean;
  ariaLabel: string;
  testIdPrefix: string;
  onClick: () => void;
}) {
  const colorId = sanitizeTestIdPart(option.color);

  return (
    <button
      type="button"
      data-testid={`${testIdPrefix}-${target}-${colorId}`}
      role="menuitemradio"
      aria-checked={selected}
      className={`flex w-full items-center whitespace-nowrap rounded px-2 py-1.5 text-left text-[13px] ${
        selected
          ? "bg-gray-100 text-gray-800"
          : "text-gray-700 hover:bg-gray-100"
      }`}
      aria-label={ariaLabel}
      onClick={onClick}
    >
      {selected ? (
        <span className="mr-1.5 flex h-4 w-4 items-center justify-center text-blue-600">
          <CheckIcon />
        </span>
      ) : null}
      <ColorChoiceSwatch target={target} color={option.color} />
      <span className="sr-only">{option.color.toUpperCase()}</span>
    </button>
  );
}
