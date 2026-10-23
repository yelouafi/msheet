import {
  useCallback,
  useRef,
  useState,
} from "react";
import type { ConditionalFormatIconSetId } from "./spreadsheet-ui-session";
import { CheckIcon, ChevronDownIcon } from "./icons";
import { ConditionalFormatIconSetPreview } from "./conditional-format-icon-set-preview";
import {useUiStrings} from "./kit/ui-language";
import { MenuItem } from "./kit/Menu";
import { PopoverMenu } from "./kit/PopoverMenu";
import type {UiMessageKey} from "./ui-messages";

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
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const close = useCallback(() => setOpen(false), []);
  // Roving tab stop: the focused option (initially the selected one) is the menu's only Tab stop.
  const selectedIndex = Math.max(0, ICON_SET_OPTIONS.findIndex((option) => option.value === value));
  const [focusedIndex, setFocusedIndex] = useState(selectedIndex);
  const currentOption = ICON_SET_OPTIONS[selectedIndex]!;
  const openMenu = () => {setFocusedIndex(selectedIndex); setOpen(true);};

  return (
    <div className="relative">
      <button
        ref={buttonRef}
        type="button"
        data-testid="conditional-format-icon-set-select"
        className="flex h-8 w-full items-center justify-between gap-2 rounded-md border border-border-strong bg-surface px-2 text-left text-control text-fg hover:bg-surface-muted focus:outline-none focus:ring-2 focus:ring-focus"
        aria-label={t("conditionalFormat.iconSetStyle")}
        aria-haspopup="menu"
        aria-expanded={open}
        onFocus={onFocus}
        onClick={() => open ? close() : openMenu()}
        onKeyDown={(event) => {
          if (event.key !== "ArrowDown" && event.key !== "ArrowUp") return;
          event.preventDefault();
          openMenu();
        }}
      >
        <span className="flex min-w-0 items-center gap-2">
          <ConditionalFormatIconSetPreview iconSet={value} className="shrink-0 gap-1" />
          <span className="min-w-0 truncate text-fg-secondary">{t(currentOption.label)}</span>
        </span>
        <ChevronDownIcon className={`shrink-0 text-fg-muted ${open ? "rotate-180" : ""}`} />
      </button>
      <PopoverMenu open={open} anchorRef={buttonRef} onClose={close} label={t("conditionalFormat.iconSetStyle")}
        testId="conditional-format-icon-set-menu" matchAnchorWidth maxHeight={260}
        onFocus={event => {
          const index = ICON_SET_OPTIONS.findIndex(option => event.target.getAttribute("data-testid") === `conditional-format-icon-set-option-${option.value}`);
          if (index >= 0) setFocusedIndex(index);
        }}>
        {ICON_SET_OPTIONS.map((option, index) => {
          const selected = option.value === value, label = t(option.label);
          return (
            <MenuItem
              key={option.value}
              role="menuitemradio"
              checked={selected}
              aria-label={label}
              // Typeahead matches the name without its leading count ("traffic lights", not "3 traffic lights").
              typeaheadLabel={label.replace(/^\d+\s+/, "")}
              tabIndex={focusedIndex === index ? 0 : -1}
              testId={`conditional-format-icon-set-option-${option.value}`}
              icon={selected ? <CheckIcon /> : null}
              onClick={() => onChange(option.value)}
            >
              <ConditionalFormatIconSetPreview iconSet={option.value} className="shrink-0 gap-1" />
              <span className="min-w-0 truncate">{label}</span>
            </MenuItem>
          );
        })}
      </PopoverMenu>
    </div>
  );
}
