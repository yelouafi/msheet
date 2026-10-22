import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type ReactNode,
} from "react";
import {
  MAX_CELL_FONT_SIZE,
  MIN_CELL_FONT_SIZE,
} from "./spreadsheet-ui-session";
import { CheckIcon, ChevronDownIcon } from "./icons";
import {
  DEFAULT_FORMAT_FONT_SIZE,
  getFormatFontFamilyLabel,
  getFormatFontFamilyOptions,
  normalizeFormatFontSizeDraft,
  toFormatFontSizeValue,
} from "./format-control-utils";
import {useUiStrings} from "./kit/ui-language";
import { MenuGroup, MenuItem } from "./kit/Menu";
import { PopoverMenu } from "./kit/PopoverMenu";

export function ConditionalFontFamilyPicker({
  value,
  onChange,
}: {
  value: string | undefined;
  onChange: (value: string | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const close = useCallback(() => setOpen(false), []);
  const currentLabel = getFormatFontFamilyLabel(value, t);
  const options = getFormatFontFamilyOptions(value, t("toolbar.fontFamily.custom"));

  return (
    <div className="relative">
      <button
        type="button"
        ref={buttonRef}
        data-testid="conditional-format-font-family-button"
        className={`flex h-[30px] w-[100px] items-center justify-center gap-1 rounded-md border px-1.5 text-[13px] ${
          value
            ? "border-blue-500 bg-blue-50 text-blue-700"
            : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.fontFamily.label")}
        aria-label={t("toolbar.fontFamily.current", { label: currentLabel })}
        aria-haspopup="menu"
        aria-expanded={open}
      >
        <span
          className="min-w-0 truncate"
          style={value ? { fontFamily: value } : undefined}
        >
          {currentLabel}
        </span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      <PopoverMenu open={open} anchorRef={buttonRef} onClose={close} label={t("toolbar.fontFamily.options")} popoverClassName="w-65" maxHeight={320}>
        <MenuItem role="menuitemradio" checked={!value} icon={!value ? <CheckIcon /> : null}
          aria-label={t("toolbar.fontFamily.option", { label: t("toolbar.fontFamily.default") })} typeaheadLabel={t("toolbar.fontFamily.default")}
          onClick={() => onChange(undefined)}>
          <span className="min-w-0 truncate">{t("toolbar.fontFamily.default")}</span>
        </MenuItem>
        <MenuGroup separated>
          {options.map((option) => (
            <MenuItem key={option.value} role="menuitemradio" checked={option.value === value} icon={option.value === value ? <CheckIcon /> : null}
              // Typeahead matches the font name, not the accessible name's "Font family option:" prefix.
              aria-label={t("toolbar.fontFamily.option", { label: option.label })} typeaheadLabel={option.label} onClick={() => onChange(option.value)}>
              <span className="min-w-0 truncate" style={{ fontFamily: option.value }}>{option.label}</span>
            </MenuItem>
          ))}
        </MenuGroup>
      </PopoverMenu>
    </div>
  );
}

function FormatStepButton({
  title,
  disabled,
  onClick,
  children,
}: {
  title: string;
  disabled?: boolean;
  onClick: () => void;
  children: ReactNode;
}) {
  return (
    <button
      type="button"
      className={`flex h-full w-[22px] items-center justify-center text-gray-700 ${
        disabled
          ? "cursor-not-allowed text-gray-300"
          : "hover:bg-gray-50"
      }`}
      disabled={disabled}
      onClick={onClick}
      aria-label={title}
      title={title}
    >
      {children}
    </button>
  );
}

export function ConditionalFontSizeControls({
  value,
  onChange,
}: {
  value: number | undefined;
  onChange: (value: number | undefined) => void;
}) {
  const { t } = useUiStrings();
  const displayValue = value ?? DEFAULT_FORMAT_FONT_SIZE;
  const [draft, setDraft] = useState(String(displayValue));

  useEffect(() => {
    setDraft(String(displayValue));
  }, [displayValue]);

  const commitDraft = () => {
    const normalized = normalizeFormatFontSizeDraft(draft);
    if (normalized === undefined) {
      setDraft(String(displayValue));
      return;
    }
    onChange(toFormatFontSizeValue(normalized));
  };

  return (
    <div
      className={`flex h-[30px] w-[76px] items-center overflow-hidden rounded-md border bg-white ${
        value
          ? "border-blue-500 text-blue-700"
          : "border-gray-300 text-gray-700"
      }`}
    >
      <FormatStepButton
        title={t("toolbar.fontSize.decrease")}
        disabled={displayValue <= MIN_CELL_FONT_SIZE}
        onClick={() => onChange(toFormatFontSizeValue(displayValue - 1))}
      >
        <span className="text-[18px] leading-none">-</span>
      </FormatStepButton>
      <input
        aria-label={t("toolbar.fontSize.label")}
        title={t("toolbar.fontSize.label")}
        inputMode="numeric"
        className="h-full w-[30px] border-x border-gray-200 bg-transparent px-0 text-center text-[13px] outline-none transition-colors focus:bg-white focus:ring-1 focus:ring-inset focus:ring-blue-500"
        value={draft}
        onChange={(event) => setDraft(event.target.value.replace(/[^\d]/g, ""))}
        onBlur={commitDraft}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            commitDraft();
            event.currentTarget.blur();
          } else if (event.key === "Escape") {
            setDraft(String(displayValue));
            event.currentTarget.blur();
          }
        }}
      />
      <FormatStepButton
        title={t("toolbar.fontSize.increase")}
        disabled={displayValue >= MAX_CELL_FONT_SIZE}
        onClick={() => onChange(toFormatFontSizeValue(displayValue + 1))}
      >
        <span className="text-[18px] leading-none">+</span>
      </FormatStepButton>
    </div>
  );
}
