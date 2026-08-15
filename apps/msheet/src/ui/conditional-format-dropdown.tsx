import {
  useId,
  useRef,
  useState,
} from "react";
import { CheckIcon, ChevronDownIcon } from "./icons";
import {
  useFixedDropdownDismissal,
  useFixedDropdownPosition,
} from "./format-picker-primitives";

const CONDITIONAL_DROPDOWN_MAX_HEIGHT = 280;

export function ConditionalDropdown<T extends string>({
  value,
  options,
  ariaLabel,
  onChange,
  buttonTestId,
  menuTestId,
}: {
  value: T;
  options: Array<{ value: T; label: string }>;
  ariaLabel: string;
  onChange: (value: T) => void;
  buttonTestId?: string;
  menuTestId?: string;
}) {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
  const currentOption = options.find((option) => option.value === value) ?? options[0];
  const position = useFixedDropdownPosition({
    open,
    anchorRef: buttonRef,
    width: "anchor",
    maxHeight: CONDITIONAL_DROPDOWN_MAX_HEIGHT,
    minHeight: 96,
    openAboveStrategy: "when-below-cramped",
    minimumComfortableHeight: 140,
    recalculationKey: options.length,
  });
  useFixedDropdownDismissal(open, rootRef, buttonRef, setOpen);

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        ref={buttonRef}
        data-testid={buttonTestId}
        className="flex h-[32px] w-full min-w-0 items-center justify-between rounded-md border border-gray-300 bg-white px-2 text-left text-[13px] text-gray-800 hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500"
        aria-label={ariaLabel}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        onClick={() => setOpen((current) => !current)}
      >
        <span className="min-w-0 truncate">{currentOption?.label ?? ""}</span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          id={menuId}
          data-testid={menuTestId}
          role="menu"
          aria-label={ariaLabel}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? 0,
            maxHeight: position?.maxHeight ?? CONDITIONAL_DROPDOWN_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          {options.map((option) => {
            const selected = option.value === value;
            return (
              <button
                key={option.value}
                type="button"
                role="menuitemradio"
                aria-checked={selected}
                className={`relative flex min-h-[30px] w-full items-center px-8 py-1 text-left text-[13px] ${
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
                <span className="min-w-0 truncate">{option.label}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
