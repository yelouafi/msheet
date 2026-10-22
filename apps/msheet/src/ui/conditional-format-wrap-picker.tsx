import {
  useCallback,
  useRef,
  useState,
} from "react";
import type { CellWrapStyle } from "./spreadsheet-ui-session";
import { CheckIcon, ChevronDownIcon, WrapStyleIcon } from "./icons";
import { getTextWrapOptions } from "./format-control-utils";
import {useUiStrings} from "./kit/ui-language";
import { MenuGroup, MenuItem } from "./kit/Menu";
import { PopoverMenu } from "./kit/PopoverMenu";

export function ConditionalWrapPicker({
  value,
  onChange,
}: {
  value: CellWrapStyle | undefined;
  onChange: (value: CellWrapStyle | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const close = useCallback(() => setOpen(false), []);
  const iconValue = value ?? "overflow";
  const options = getTextWrapOptions(t);

  return (
    <div className="relative">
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
      >
        <WrapStyleIcon value={iconValue} />
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      <PopoverMenu open={open} anchorRef={buttonRef} onClose={close} label={t("toolbar.textWrapping.options")} popoverClassName="w-45">
        <MenuItem role="menuitemradio" checked={!value} icon={!value ? <CheckIcon /> : null} onClick={() => onChange(undefined)}>
          <span className="min-w-0 truncate">{t("toolbar.displayFormat.automatic")}</span>
        </MenuItem>
        <MenuGroup separated>
          {options.map((option) => (
            <MenuItem key={option.value} role="menuitemradio" checked={option.value === value}
              icon={option.value === value ? <CheckIcon /> : null} onClick={() => onChange(option.value)}>
              <WrapStyleIcon value={option.value} />
              <span className="min-w-0 truncate">{option.label}</span>
            </MenuItem>
          ))}
        </MenuGroup>
      </PopoverMenu>
    </div>
  );
}
