import {
  useId,
  useRef,
  useState,
} from "react";
import type { CellWrapStyle } from "./spreadsheet-ui-session";
import { CheckIcon, ChevronDownIcon, WrapStyleIcon } from "./icons";
import { getTextWrapOptions } from "./format-control-utils";
import {
  useFixedDropdownDismissal,
  useFixedDropdownPosition,
} from "./format-picker-primitives";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

const WRAP_PICKER_WIDTH = 180;
const WRAP_PICKER_MAX_HEIGHT = 220;

export function ConditionalWrapPicker({
  value,
  onChange,
}: {
  value: CellWrapStyle | undefined;
  onChange: (value: CellWrapStyle | undefined) => void;
}) {
  const { t } = useConditionalFormatUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
  const iconValue = value ?? "overflow";
  const options = getTextWrapOptions(t);
  const position = useFixedDropdownPosition({
    open,
    anchorRef: buttonRef,
    width: WRAP_PICKER_WIDTH,
    maxHeight: WRAP_PICKER_MAX_HEIGHT,
    minHeight: 120,
  });
  useFixedDropdownDismissal(open, rootRef, buttonRef, setOpen);

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        ref={buttonRef}
        className={`flex h-[30px] min-w-[34px] items-center justify-center gap-1 rounded-md border px-2 text-[13px] ${
          value
            ? "border-blue-500 bg-blue-50 text-blue-700"
            : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.textWrapping.label")}
        aria-label={t("toolbar.textWrapping.label")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <WrapStyleIcon value={iconValue} />
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.textWrapping.options")}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? WRAP_PICKER_WIDTH,
            maxHeight: position?.maxHeight ?? WRAP_PICKER_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          <button
            type="button"
            role="menuitemradio"
            aria-checked={!value}
            className={`relative flex min-h-[30px] w-full items-center gap-2 px-8 py-1 text-left text-[13px] ${
              !value
                ? "bg-blue-50 text-blue-700"
                : "text-gray-800 hover:bg-gray-50"
            }`}
            onClick={() => {
              onChange(undefined);
              setOpen(false);
              window.requestAnimationFrame(() => buttonRef.current?.focus());
            }}
          >
            <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
              {!value ? <CheckIcon /> : null}
            </span>
            <span className="min-w-0 truncate">{t("toolbar.displayFormat.automatic")}</span>
          </button>
          <div className="border-t border-gray-200 py-1">
            {options.map((option) => {
              const selected = option.value === value;
              return (
                <button
                  key={option.value}
                  type="button"
                  role="menuitemradio"
                  aria-checked={selected}
                  className={`relative flex min-h-[30px] w-full items-center gap-2 px-8 py-1 text-left text-[13px] ${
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
                  <span className="shrink-0">
                    <WrapStyleIcon value={option.value} />
                  </span>
                  <span className="min-w-0 truncate">{option.label}</span>
                </button>
              );
            })}
          </div>
        </div>
      ) : null}
    </div>
  );
}
