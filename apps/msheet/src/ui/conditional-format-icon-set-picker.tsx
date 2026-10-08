import {
  useEffect,
  useId,
  useRef,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
} from "react";
import type { ConditionalFormatIconSetId } from "./spreadsheet-ui-session";
import { CheckIcon, ChevronDownIcon } from "./icons";
import {
  useFixedDropdownDismissal,
  useFixedDropdownPosition,
} from "./format-picker-primitives";
import { ConditionalFormatIconSetPreview } from "./conditional-format-icon-set-preview";
import { useConditionalFormatUiStrings, type UiMessageKey } from "./conditional-format-ui-language";

const ICON_SET_PICKER_MAX_HEIGHT = 260;
const ICON_SET_TYPEAHEAD_RESET_MS = 700;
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
  const { t } = useConditionalFormatUiStrings();
  const [open, setOpen] = useState(false);
  const [focusedIndex, setFocusedIndex] = useState(0);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const optionRefs = useRef<Array<HTMLButtonElement | null>>([]);
  const typeaheadRef = useRef("");
  const typeaheadTimerRef = useRef<number | null>(null);
  const menuId = useId();
  const currentOption = ICON_SET_OPTIONS.find((option) => option.value === value)
    ?? ICON_SET_OPTIONS[0]!;
  const selectedIndex = Math.max(0, ICON_SET_OPTIONS.findIndex((option) => option.value === value));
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

  const resetTypeahead = () => {
    typeaheadRef.current = "";
    if (typeaheadTimerRef.current !== null) {
      window.clearTimeout(typeaheadTimerRef.current);
      typeaheadTimerRef.current = null;
    }
  };

  const focusOption = (index: number) => {
    const normalizedIndex = (
      index + ICON_SET_OPTIONS.length
    ) % ICON_SET_OPTIONS.length;
    setFocusedIndex(normalizedIndex);
    const option = optionRefs.current[normalizedIndex];
    option?.focus();
    option?.scrollIntoView?.({ block: "nearest" });
  };

  const openMenu = () => {
    resetTypeahead();
    setFocusedIndex(selectedIndex);
    setOpen(true);
  };

  const closeMenu = ({ restoreFocus = true } = {}) => {
    resetTypeahead();
    setOpen(false);
    if (restoreFocus) {
      window.requestAnimationFrame(() => buttonRef.current?.focus());
    }
  };

  const selectOption = (index: number) => {
    const option = ICON_SET_OPTIONS[index];
    if (!option) return;
    onChange(option.value);
    closeMenu();
  };

  const handleMenuKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    const activeIndex = optionRefs.current.findIndex((option) => option === document.activeElement);
    const currentIndex = activeIndex >= 0 ? activeIndex : focusedIndex;
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      focusOption(currentIndex + (event.key === "ArrowDown" ? 1 : -1));
      return;
    }
    if (event.key === "Home" || event.key === "End") {
      event.preventDefault();
      focusOption(event.key === "Home" ? 0 : ICON_SET_OPTIONS.length - 1);
      return;
    }
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      selectOption(currentIndex);
      return;
    }
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      closeMenu();
      return;
    }
    if (event.key === "Tab") {
      resetTypeahead();
      setOpen(false);
      return;
    }
    if (event.key.length !== 1 || event.altKey || event.ctrlKey || event.metaKey) return;

    const key = event.key.toLocaleLowerCase();
    typeaheadRef.current += key;
    if (typeaheadTimerRef.current !== null) {
      window.clearTimeout(typeaheadTimerRef.current);
    }
    typeaheadTimerRef.current = window.setTimeout(resetTypeahead, ICON_SET_TYPEAHEAD_RESET_MS);
    const bufferedSearch = typeaheadRef.current;
    const repeatedCharacter = [...bufferedSearch].every((character) => character === key);
    const search = repeatedCharacter ? key : bufferedSearch;
    const startOffset = repeatedCharacter || bufferedSearch.length === 1 ? 1 : 0;
    for (let offset = startOffset; offset < ICON_SET_OPTIONS.length + startOffset; offset += 1) {
      const index = (currentIndex + offset) % ICON_SET_OPTIONS.length;
      const label = t(ICON_SET_OPTIONS[index]!.label).toLocaleLowerCase();
      const labelWithoutCount = label.replace(/^\d+\s+/, "");
      if (label.startsWith(search) || labelWithoutCount.startsWith(search)) {
        event.preventDefault();
        focusOption(index);
        break;
      }
    }
  };

  useEffect(() => {
    if (!open) return undefined;
    const frame = window.requestAnimationFrame(() => {
      const option = optionRefs.current[focusedIndex];
      option?.focus();
      option?.scrollIntoView?.({ block: "nearest" });
    });
    return () => window.cancelAnimationFrame(frame);
  }, [focusedIndex, open]);

  useEffect(() => () => resetTypeahead(), []);

  return (
    <div ref={rootRef} className="relative">
      <button
        ref={buttonRef}
        type="button"
        data-testid="conditional-format-icon-set-select"
        className="flex h-8 w-full items-center justify-between gap-2 rounded-md border border-gray-300 bg-white px-2 text-left text-[12px] text-gray-800 hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500"
        aria-label={t("conditionalFormat.iconSetStyle")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        onFocus={onFocus}
        onClick={() => open ? closeMenu({ restoreFocus: false }) : openMenu()}
        onKeyDown={(event) => {
          if (event.key !== "ArrowDown" && event.key !== "ArrowUp") return;
          event.preventDefault();
          openMenu();
        }}
      >
        <span className="flex min-w-0 items-center gap-2">
          <ConditionalFormatIconSetPreview iconSet={value} className="shrink-0 gap-1" />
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
          onKeyDown={handleMenuKeyDown}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? 0,
            maxHeight: position?.maxHeight ?? ICON_SET_PICKER_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          {ICON_SET_OPTIONS.map((option, index) => {
            const selected = option.value === value;
            return (
              <button
                key={option.value}
                ref={(node) => {
                  optionRefs.current[index] = node;
                }}
                type="button"
                role="menuitemradio"
                aria-checked={selected}
                aria-label={t(option.label)}
                tabIndex={focusedIndex === index ? 0 : -1}
                data-testid={`conditional-format-icon-set-option-${option.value}`}
                className={`relative flex min-h-[36px] w-full items-center gap-2 py-1 pl-8 pr-2 text-left text-[12px] outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-blue-500 ${
                  selected
                    ? "bg-blue-50 text-blue-700"
                    : "text-gray-800 hover:bg-gray-50"
                }`}
                onFocus={() => setFocusedIndex(index)}
                onClick={() => selectOption(index)}
              >
                <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
                  {selected ? <CheckIcon /> : null}
                </span>
                <ConditionalFormatIconSetPreview iconSet={option.value} className="shrink-0 gap-1" />
                <span className="min-w-0 truncate">{t(option.label)}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
