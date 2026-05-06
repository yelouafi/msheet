import {
  useId,
  useRef,
  useState,
} from "react";
import { getTextWrapOptions } from "./format-control-utils";
import {
  ChevronDownIcon,
  WrapStyleIcon,
} from "./icons";
import type { CellWrapStyle } from "./spreadsheet-ui-session";
import { useDismissibleMenu } from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";

interface WrapPickerProps {
  value: CellWrapStyle;
  onChange: (value: CellWrapStyle) => void;
}

export function WrapPicker({
  value,
  onChange,
}: WrapPickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const options = getTextWrapOptions(t);
  useDismissibleMenu(open, rootRef, setOpen);

  return (
    <div ref={rootRef} className="relative">
      <button
        className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center gap-1 hover:bg-gray-200 active:bg-gray-300 ${
          value !== "overflow" ? "bg-gray-200" : ""
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.textWrapping.label")}
        aria-label={t("toolbar.textWrapping.label")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <WrapStyleIcon value={value} />
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.textWrapping.options")}
          className="absolute left-0 top-full z-40 mt-1.5 w-[220px] rounded-lg border border-gray-300 bg-white p-2 shadow-lg"
        >
          {options.map((option) => {
            const selected = option.value === value;
            return (
              <button
                key={option.value}
                type="button"
                role="menuitemradio"
                aria-checked={selected}
                className="relative flex w-full items-center gap-3 rounded-md py-2 pl-5 pr-3 text-left text-[13px] hover:bg-gray-100"
                onClick={() => {
                  onChange(option.value);
                  setOpen(false);
                }}
              >
                {selected ? (
                  <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[13px] text-blue-600" aria-hidden="true">
                    {"\u2713"}
                  </span>
                ) : null}
                <span className="shrink-0">
                  <WrapStyleIcon value={option.value} />
                </span>
                <span className="whitespace-nowrap">{option.label}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
