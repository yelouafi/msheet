import type {
  FilterHeaderColorOption,
  WorksheetColorTarget,
} from "./spreadsheet-ui-session";
import { CheckIcon } from "./icons";
import { MenuSubmenu } from "./MenuSubmenu";
import {
  ColorChoiceSwatch,
  ColorFieldTrigger,
  ColorTargetRow,
} from "./filter-header-menu-controls";
import {
  getColorTargetLabel,
  sanitizeTestIdPart,
} from "./filter-header-menu-utils";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

const COLOR_TARGETS = ["bgColor", "textColor"] as const;

interface FilterHeaderColorFieldMenuProps {
  ariaLabelKey: Extract<
    UiMessageKey,
    "filterMenu.sortByColorOption" | "filterMenu.filterByColorOption"
  >;
  closeSignal: string | number;
  colorGroups: Record<WorksheetColorTarget, FilterHeaderColorOption[]>;
  disabled: boolean;
  displayTarget: WorksheetColorTarget | undefined;
  highlightSelectedTarget?: boolean;
  menuLabel: string;
  menuTestId: string;
  ownerId: string;
  selectedOptionKey: string | undefined;
  targetCloseSignal: string | number;
  targetMenuTestIdPrefix: string;
  targetTriggerTestIdPrefix: string;
  triggerTestId: string;
  valueLabel: string;
  onSelectColor: (
    target: WorksheetColorTarget,
    option: FilterHeaderColorOption,
    close: () => void,
  ) => void;
  optionTestIdPrefix: string;
}

export function FilterHeaderColorFieldMenu({
  ariaLabelKey,
  closeSignal,
  colorGroups,
  disabled,
  displayTarget,
  highlightSelectedTarget = false,
  menuLabel,
  menuTestId,
  ownerId,
  selectedOptionKey,
  targetCloseSignal,
  targetMenuTestIdPrefix,
  targetTriggerTestIdPrefix,
  triggerTestId,
  valueLabel,
  onSelectColor,
  optionTestIdPrefix,
}: FilterHeaderColorFieldMenuProps) {
  const { t } = useUiStrings();

  return (
    <MenuSubmenu
      ownerId={ownerId}
      triggerTestId={triggerTestId}
      menuTestId={menuTestId}
      menuLabel={menuLabel}
      disabled={disabled}
      placement="bottom"
      width={168}
      closeSignal={closeSignal}
      triggerClassName="w-full text-left"
      menuClassName="fixed z-[73] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
      triggerContent={(
        <ColorFieldTrigger
          valueLabel={valueLabel}
          disabled={disabled}
        />
      )}
    >
      <>
        {COLOR_TARGETS.map((target) => {
          const options = colorGroups[target];
          const targetDisabled = options.length === 0;
          const targetSelected = displayTarget === target;

          return (
            <MenuSubmenu
              key={target}
              ownerId={ownerId}
              triggerTestId={`${targetTriggerTestIdPrefix}-${target}`}
              menuTestId={`${targetMenuTestIdPrefix}-${target}-menu`}
              menuLabel={target === "bgColor" ? t("filterMenu.cellColorChoices") : t("filterMenu.textColorChoices")}
              disabled={targetDisabled}
              width={136}
              triggerRole="menuitem"
              closeSignal={targetCloseSignal}
              triggerClassName={`flex w-full items-center rounded px-2 py-1.5 text-left text-[13px] ${
                targetDisabled
                  ? "cursor-not-allowed text-gray-400"
                  : highlightSelectedTarget && targetSelected
                    ? "bg-gray-100 text-gray-800"
                    : "text-gray-700 hover:bg-gray-100"
              } whitespace-nowrap`}
              menuClassName="fixed z-[74] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
              triggerContent={(
                <ColorTargetRow
                  label={getColorTargetLabel(t, target)}
                  selected={targetSelected}
                  disabled={targetDisabled}
                />
              )}
            >
              {({ close }) => (
                <>
                  {options.map((option) => (
                    <ColorMenuOptionButton
                      key={option.key}
                      option={option}
                      target={target}
                      selected={selectedOptionKey === option.key}
                      ariaLabel={t(ariaLabelKey, {
                        kind: getColorTargetLabel(t, target).toLowerCase(),
                        color: option.color.toUpperCase(),
                      })}
                      testIdPrefix={optionTestIdPrefix}
                      onClick={() => onSelectColor(target, option, close)}
                    />
                  ))}
                </>
              )}
            </MenuSubmenu>
          );
        })}
      </>
    </MenuSubmenu>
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
