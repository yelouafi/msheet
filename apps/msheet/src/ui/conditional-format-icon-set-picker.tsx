import {
  useId,
  useRef,
  useState,
} from "react";
import type { ConditionalFormatIconSetId } from "./spreadsheet-ui-session";
import { CheckIcon, ChevronDownIcon } from "./icons";
import {
  useFixedDropdownDismissal,
  useFixedDropdownPosition,
} from "./format-picker-primitives";
import { ConditionalFormatIconSetPreview } from "./conditional-format-icon-set-preview";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

const ICON_SET_PICKER_MAX_HEIGHT = 260;
const ICON_SET_OPTIONS: ReadonlyArray<{
  label: UiMessageKey;
  value: ConditionalFormatIconSetId;
}> = [
  { label: "conditionalFormat.iconSet3Arrows", value: "3Arrows" },
  { label: "conditionalFormat.iconSet3ArrowsGray", value: "3ArrowsGray" },
  { label: "conditionalFormat.iconSet3TrafficLights1", value: "3TrafficLights1" },
  { label: "conditionalFormat.iconSet3TrafficLights2", value: "3TrafficLights2" },
];

export function ConditionalFormatIconSetPicker({
  value,
  onChange,
  onFocus,
}: {
  value: ConditionalFormatIconSetId;
  onChange: (value: ConditionalFormatIconSetId) => void;
  onFocus: () => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
  const currentOption = ICON_SET_OPTIONS.find((option) => option.value === value)
    ?? ICON_SET_OPTIONS[0]!;
  const position = useFixedDropdownPosition({
    open,
    anchorRef: buttonRef,
    width: "anchor",
    maxHeight: ICON_SET_PICKER_MAX_HEIGHT,
    minHeight: 160,
    openAboveStrategy: "when-below-cramped",
    minimumComfortableHeight: 180,
  });
  useFixedDropdownDismissal(open, rootRef, buttonRef, setOpen);

  return (
    <div ref={rootRef} className="relative">
      <button
        ref={buttonRef}
        type="button"
        data-testid="conditional-format-icon-set-select"
        className="flex min-h-[40px] w-full items-center justify-between gap-3 rounded-md border border-gray-300 bg-white px-3 text-left text-[13px] text-gray-800 hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500"
        aria-label={t("conditionalFormat.iconSetStyle")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        onFocus={onFocus}
        onClick={() => setOpen((current) => !current)}
      >
        <span className="flex min-w-0 items-center gap-3">
          <ConditionalFormatIconSetPreview iconSet={value} className="shrink-0 gap-1.5" />
          <span className="min-w-0 truncate text-gray-600">{t(currentOption.label)}</span>
        </span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          id={menuId}
          data-testid="conditional-format-icon-set-menu"
          role="menu"
          aria-label={t("conditionalFormat.iconSetStyle")}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? 0,
            maxHeight: position?.maxHeight ?? ICON_SET_PICKER_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          {ICON_SET_OPTIONS.map((option) => {
            const selected = option.value === value;
            return (
              <button
                key={option.value}
                type="button"
                role="menuitemradio"
                aria-checked={selected}
                data-testid={`conditional-format-icon-set-option-${option.value}`}
                className={`relative flex min-h-[42px] w-full items-center gap-3 py-1.5 pl-8 pr-3 text-left text-[13px] ${
                  selected
                    ? "bg-blue-50 text-blue-700"
                    : "text-gray-800 hover:bg-gray-50"
                }`}
                onClick={() => {
                  onChange(option.value);
                  setOpen(false);
                  window.requestAnimationFrame(() => buttonRef.current?.focus());
                }}
              >
                <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
                  {selected ? <CheckIcon /> : null}
                </span>
                <ConditionalFormatIconSetPreview iconSet={option.value} className="shrink-0 gap-1.5" />
                <span className="min-w-0 truncate">{t(option.label)}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
