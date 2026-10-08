import {
  useEffect,
  useId,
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
import {
  useFixedDropdownDismissal,
  useFixedDropdownPosition,
} from "./format-picker-primitives";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

const FONT_FAMILY_PICKER_WIDTH = 260;
const FONT_FAMILY_PICKER_MAX_HEIGHT = 320;

export function ConditionalFontFamilyPicker({
  value,
  onChange,
}: {
  value: string | undefined;
  onChange: (value: string | undefined) => void;
}) {
  const { t } = useConditionalFormatUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const menuId = useId();
  const currentLabel = getFormatFontFamilyLabel(value, t);
  const options = getFormatFontFamilyOptions(value, t("toolbar.fontFamily.custom"));
  const position = useFixedDropdownPosition({
    open,
    anchorRef: buttonRef,
    width: FONT_FAMILY_PICKER_WIDTH,
    maxHeight: FONT_FAMILY_PICKER_MAX_HEIGHT,
    minHeight: 160,
  });
  useFixedDropdownDismissal(open, rootRef, buttonRef, setOpen);

  useEffect(() => {
    if (!open) return undefined;

    window.requestAnimationFrame(() => {
      const selected = menuRef.current?.querySelector<HTMLElement>(
        '[role="menuitemradio"][aria-checked="true"]',
      );
      if (selected && typeof selected.scrollIntoView === "function") {
        selected.scrollIntoView({ block: "nearest" });
      }
    });
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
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
        aria-controls={menuId}
      >
        <span
          className="min-w-0 truncate"
          style={value ? { fontFamily: value } : undefined}
        >
          {currentLabel}
        </span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          ref={menuRef}
          id={menuId}
          role="menu"
          aria-label={t("toolbar.fontFamily.options")}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? FONT_FAMILY_PICKER_WIDTH,
            maxHeight: position?.maxHeight ?? FONT_FAMILY_PICKER_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          <button
            type="button"
            role="menuitemradio"
            aria-label={t("toolbar.fontFamily.option", { label: t("toolbar.fontFamily.default") })}
            aria-checked={!value}
            className={`relative flex min-h-[30px] w-full items-center px-8 py-1 text-left text-[13px] ${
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
            <span className="min-w-0 truncate">{t("toolbar.fontFamily.default")}</span>
          </button>
          <div className="border-t border-gray-200 py-1">
            {options.map((option) => {
              const selected = option.value === value;
              return (
                <button
                  key={option.value}
                  type="button"
                  role="menuitemradio"
                  aria-label={t("toolbar.fontFamily.option", { label: option.label })}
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
                  <span
                    className="min-w-0 truncate"
                    style={{ fontFamily: option.value }}
                  >
                    {option.label}
                  </span>
                </button>
              );
            })}
          </div>
        </div>
      ) : null}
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
  const { t } = useConditionalFormatUiStrings();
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
