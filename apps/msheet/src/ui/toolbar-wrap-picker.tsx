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
import type {
  CellWrapStyle,
  SpreadsheetToolbarFormattingCommand,
  SpreadsheetToolbarWrapStyleOption,
} from "./spreadsheet-ui-session";
import { useDismissibleMenu } from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import { getSpreadsheetSemanticCommandId } from "./spreadsheet-command-ids";

interface WrapPickerProps {
  options: readonly SpreadsheetToolbarWrapStyleOption[];
  value: CellWrapStyle;
  onSelect: (command: SpreadsheetToolbarFormattingCommand) => void;
}

export function WrapPicker({
  options,
  value,
  onSelect,
}: WrapPickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const labelByValue = new Map(
    getTextWrapOptions(t).map((option) => [option.value, option.label]),
  );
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
            const label = labelByValue.get(option.wrapStyle) ?? option.wrapStyle;
            return (
              <button
                key={option.wrapStyle}
                type="button"
                data-command-id={getSpreadsheetSemanticCommandId(option.command)}
                role="menuitemradio"
                aria-checked={option.active}
                disabled={!option.enabled}
                className={`relative flex w-full items-center gap-3 rounded-md py-2 pl-5 pr-3 text-left text-[13px] ${
                  option.enabled
                    ? "hover:bg-gray-100"
                    : "cursor-not-allowed text-gray-400"
                }`}
                onClick={() => {
                  if (!option.enabled) return;
                  onSelect(option.command);
                  setOpen(false);
                }}
              >
                {option.active ? (
                  <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[13px] text-blue-600" aria-hidden="true">
                    {"\u2713"}
                  </span>
                ) : null}
                <span className="shrink-0">
                  <WrapStyleIcon value={option.wrapStyle} />
                </span>
                <span className="whitespace-nowrap">{label}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}
