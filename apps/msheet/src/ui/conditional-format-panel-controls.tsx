import {
  useEffect,
  useId,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from "react";
import {
  MAX_CELL_FONT_SIZE,
  MIN_CELL_FONT_SIZE,
  getDisplayFormatMenuSections,
  getDisplayFormatPreview,
  getDisplayFormatUiLabel,
  normalizeCellFontSize,
  type CellWrapStyle,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { CheckIcon, ChevronDownIcon, WrapStyleIcon } from "./icons";
import { CELL_TEXT_SIZE } from "./cell-text-layout";
import { FONT_FAMILY_OPTIONS } from "./font-family-options";
import { useUiStrings } from "./ui-i18n";

const DISPLAY_FORMAT_PICKER_GAP = 4;
const DISPLAY_FORMAT_PICKER_MAX_HEIGHT = 300;
const DISPLAY_FORMAT_PICKER_WIDTH = 284;
const FONT_FAMILY_PICKER_WIDTH = 260;
const FONT_FAMILY_PICKER_MAX_HEIGHT = 320;
const CONDITIONAL_DROPDOWN_MAX_HEIGHT = 280;
const WRAP_PICKER_WIDTH = 180;
const WRAP_PICKER_MAX_HEIGHT = 220;

function getFontFamilyLabel(
  value: string | undefined,
  t: ReturnType<typeof useUiStrings>["t"],
): string {
  if (!value) return t("toolbar.fontFamily.default");
  return FONT_FAMILY_OPTIONS.find((option) => option.value === value)?.label
    ?? t("toolbar.fontFamily.custom");
}

function toConditionalFontSizeValue(fontSize: number | undefined): number | undefined {
  const normalized = normalizeCellFontSize(fontSize);
  if (normalized === undefined) return undefined;
  return normalized === CELL_TEXT_SIZE ? undefined : normalized;
}

export function FormatToolbarButton({
  title,
  active,
  onClick,
  children,
}: {
  title: string;
  active?: boolean;
  onClick: () => void;
  children: ReactNode;
}) {
  return (
    <button
      type="button"
      className={`flex h-[30px] w-[30px] items-center justify-center rounded-md border ${
        active
          ? "border-blue-500 bg-blue-50 text-blue-700"
          : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
      }`}
      onClick={onClick}
      aria-label={title}
      aria-pressed={!!active}
      title={title}
    >
      {children}
    </button>
  );
}

export function ConditionalDisplayFormatPicker({
  value,
  currencySymbol,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  onChange,
}: {
  value: string | undefined;
  currencySymbol: string;
  locale: string | undefined;
  functionLanguage: SpreadsheetSettings["functionLanguage"] | undefined;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  onChange: (value: string | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const [position, setPosition] = useState<{
    top: number;
    left: number;
    width: number;
    maxHeight: number;
  } | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
  const currentLabel = getDisplayFormatUiLabel(value, currencySymbol, locale, dateOrderPreference, t);
  const menuSections = useMemo(
    () => getDisplayFormatMenuSections({
      currencySymbol,
      locale,
      dateOrderPreference,
      includeCustom: false,
    }),
    [currencySymbol, dateOrderPreference, locale],
  );

  const updatePosition = () => {
    const button = buttonRef.current;
    if (!button) return;

    const rect = button.getBoundingClientRect();
    const viewportPadding = 8;
    const spaceBelow = window.innerHeight - rect.bottom - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const spaceAbove = rect.top - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const openAbove = spaceAbove > spaceBelow;
    const availableHeight = Math.max(160, openAbove ? spaceAbove : spaceBelow);
    const maxHeight = Math.min(DISPLAY_FORMAT_PICKER_MAX_HEIGHT, availableHeight);
    const left = Math.min(
      window.innerWidth - DISPLAY_FORMAT_PICKER_WIDTH - viewportPadding,
      Math.max(viewportPadding, rect.left),
    );

    setPosition({
      top: openAbove
        ? Math.max(viewportPadding, rect.top - DISPLAY_FORMAT_PICKER_GAP - maxHeight)
        : rect.bottom + DISPLAY_FORMAT_PICKER_GAP,
      left,
      width: DISPLAY_FORMAT_PICKER_WIDTH,
      maxHeight,
    });
  };

  useLayoutEffect(() => {
    if (!open) {
      setPosition(null);
      return undefined;
    }

    updatePosition();
    window.addEventListener("resize", updatePosition);
    window.addEventListener("scroll", updatePosition, true);
    return () => {
      window.removeEventListener("resize", updatePosition);
      window.removeEventListener("scroll", updatePosition, true);
    };
  }, [open]);

  useEffect(() => {
    if (!open) return undefined;

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      buttonRef.current?.focus();
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        ref={buttonRef}
        data-testid="conditional-format-display-format-button"
        className={`flex h-[30px] w-[108px] items-center justify-center gap-1 rounded-md border px-1.5 text-[13px] ${
          value
            ? "border-blue-500 bg-blue-50 text-blue-700"
            : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.numberFormat")}
        aria-label={t("toolbar.numberFormatCurrent", { label: currentLabel })}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <span className="shrink-0 text-[15px] font-medium leading-none">123</span>
        <span className="min-w-0 truncate">{currentLabel}</span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.numberFormatOptions")}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? DISPLAY_FORMAT_PICKER_WIDTH,
            maxHeight: position?.maxHeight ?? DISPLAY_FORMAT_PICKER_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          {menuSections.map((section, sectionIndex) => (
            <div
              key={sectionIndex}
              className={sectionIndex > 0 ? "border-t border-gray-200 py-1" : "py-1"}
            >
              {section.map((option) => {
                const selected = option.displayFormat === value || (!option.displayFormat && !value);
                const preview = getDisplayFormatPreview(
                  option,
                  locale,
                  dateOrderPreference,
                  decimalSeparator,
                  thousandsSeparator,
                  functionLanguage,
                );
                return (
                  <button
                    key={`${option.id}-${option.displayFormat ?? "automatic"}`}
                    type="button"
                    role="menuitemradio"
                    aria-checked={selected}
                    className={`relative grid min-h-[30px] w-full grid-cols-[minmax(0,1fr)_auto] items-center gap-2 px-8 py-1 text-left text-[13px] ${
                      selected
                        ? "bg-blue-50 text-blue-700"
                        : "text-gray-800 hover:bg-gray-50"
                    }`}
                    onClick={() => {
                      onChange(option.displayFormat);
                      setOpen(false);
                      window.requestAnimationFrame(() => buttonRef.current?.focus());
                    }}
                  >
                    <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
                      {selected ? <CheckIcon /> : null}
                    </span>
                    <span className="min-w-0 truncate">{t(option.labelKey)}</span>
                    {preview ? (
                      <span className="max-w-[120px] truncate text-[12px] text-gray-500">
                        {preview}
                      </span>
                    ) : null}
                  </button>
                );
              })}
            </div>
          ))}
        </div>
      ) : null}
    </div>
  );
}

export function ConditionalFontFamilyPicker({
  value,
  onChange,
}: {
  value: string | undefined;
  onChange: (value: string | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const [position, setPosition] = useState<{
    top: number;
    left: number;
    width: number;
    maxHeight: number;
  } | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const menuId = useId();
  const currentLabel = getFontFamilyLabel(value, t);
  const options = value && !FONT_FAMILY_OPTIONS.some((option) => option.value === value)
    ? [{ label: t("toolbar.fontFamily.custom"), value }, ...FONT_FAMILY_OPTIONS]
    : FONT_FAMILY_OPTIONS;

  const updatePosition = () => {
    const button = buttonRef.current;
    if (!button) return;

    const rect = button.getBoundingClientRect();
    const viewportPadding = 8;
    const spaceBelow = window.innerHeight - rect.bottom - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const spaceAbove = rect.top - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const openAbove = spaceAbove > spaceBelow;
    const availableHeight = Math.max(160, openAbove ? spaceAbove : spaceBelow);
    const maxHeight = Math.min(FONT_FAMILY_PICKER_MAX_HEIGHT, availableHeight);
    const left = Math.min(
      window.innerWidth - FONT_FAMILY_PICKER_WIDTH - viewportPadding,
      Math.max(viewportPadding, rect.left),
    );

    setPosition({
      top: openAbove
        ? Math.max(viewportPadding, rect.top - DISPLAY_FORMAT_PICKER_GAP - maxHeight)
        : rect.bottom + DISPLAY_FORMAT_PICKER_GAP,
      left,
      width: FONT_FAMILY_PICKER_WIDTH,
      maxHeight,
    });
  };

  useLayoutEffect(() => {
    if (!open) {
      setPosition(null);
      return undefined;
    }

    updatePosition();
    window.addEventListener("resize", updatePosition);
    window.addEventListener("scroll", updatePosition, true);
    return () => {
      window.removeEventListener("resize", updatePosition);
      window.removeEventListener("scroll", updatePosition, true);
    };
  }, [open]);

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

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      buttonRef.current?.focus();
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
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
  const { t } = useUiStrings();
  const displayValue = value ?? CELL_TEXT_SIZE;
  const [draft, setDraft] = useState(String(displayValue));

  useEffect(() => {
    setDraft(String(displayValue));
  }, [displayValue]);

  const commitDraft = () => {
    const normalized = normalizeCellFontSize(Number.parseInt(draft, 10));
    if (normalized === undefined) {
      setDraft(String(displayValue));
      return;
    }
    onChange(toConditionalFontSizeValue(normalized));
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
        onClick={() => onChange(toConditionalFontSizeValue(displayValue - 1))}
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
        onClick={() => onChange(toConditionalFontSizeValue(displayValue + 1))}
      >
        <span className="text-[18px] leading-none">+</span>
      </FormatStepButton>
    </div>
  );
}

export function ConditionalWrapPicker({
  value,
  onChange,
}: {
  value: CellWrapStyle | undefined;
  onChange: (value: CellWrapStyle | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const [position, setPosition] = useState<{
    top: number;
    left: number;
    width: number;
    maxHeight: number;
  } | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
  const iconValue = value ?? "overflow";
  const options: Array<{ value: CellWrapStyle; label: string }> = [
    { value: "overflow", label: t("toolbar.textWrapping.overflow") },
    { value: "wrap", label: t("toolbar.textWrapping.wrap") },
    { value: "clip", label: t("toolbar.textWrapping.clip") },
  ];

  const updatePosition = () => {
    const button = buttonRef.current;
    if (!button) return;

    const rect = button.getBoundingClientRect();
    const viewportPadding = 8;
    const spaceBelow = window.innerHeight - rect.bottom - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const spaceAbove = rect.top - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const openAbove = spaceAbove > spaceBelow;
    const availableHeight = Math.max(120, openAbove ? spaceAbove : spaceBelow);
    const maxHeight = Math.min(WRAP_PICKER_MAX_HEIGHT, availableHeight);
    const left = Math.min(
      window.innerWidth - WRAP_PICKER_WIDTH - viewportPadding,
      Math.max(viewportPadding, rect.left),
    );

    setPosition({
      top: openAbove
        ? Math.max(viewportPadding, rect.top - DISPLAY_FORMAT_PICKER_GAP - maxHeight)
        : rect.bottom + DISPLAY_FORMAT_PICKER_GAP,
      left,
      width: WRAP_PICKER_WIDTH,
      maxHeight,
    });
  };

  useLayoutEffect(() => {
    if (!open) {
      setPosition(null);
      return undefined;
    }

    updatePosition();
    window.addEventListener("resize", updatePosition);
    window.addEventListener("scroll", updatePosition, true);
    return () => {
      window.removeEventListener("resize", updatePosition);
      window.removeEventListener("scroll", updatePosition, true);
    };
  }, [open]);

  useEffect(() => {
    if (!open) return undefined;

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      buttonRef.current?.focus();
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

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
  const [position, setPosition] = useState<{
    top: number;
    left: number;
    width: number;
    maxHeight: number;
  } | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
  const currentOption = options.find((option) => option.value === value) ?? options[0];

  const updatePosition = () => {
    const button = buttonRef.current;
    if (!button) return;

    const rect = button.getBoundingClientRect();
    const viewportPadding = 8;
    const spaceBelow = window.innerHeight - rect.bottom - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const spaceAbove = rect.top - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const minimumComfortableHeight = 140;
    const openAbove = spaceBelow < minimumComfortableHeight && spaceAbove > spaceBelow;
    const availableHeight = openAbove ? spaceAbove : spaceBelow;
    const width = rect.width;
    const left = Math.min(
      window.innerWidth - width - viewportPadding,
      Math.max(viewportPadding, rect.left),
    );
    const maxHeight = Math.min(
      CONDITIONAL_DROPDOWN_MAX_HEIGHT,
      Math.max(96, availableHeight),
    );

    setPosition({
      top: openAbove
        ? Math.max(viewportPadding, rect.top - DISPLAY_FORMAT_PICKER_GAP - maxHeight)
        : rect.bottom + DISPLAY_FORMAT_PICKER_GAP,
      left,
      width,
      maxHeight,
    });
  };

  useLayoutEffect(() => {
    if (!open) {
      setPosition(null);
      return undefined;
    }

    updatePosition();
    window.addEventListener("resize", updatePosition);
    window.addEventListener("scroll", updatePosition, true);
    return () => {
      window.removeEventListener("resize", updatePosition);
      window.removeEventListener("scroll", updatePosition, true);
    };
  }, [open, options.length]);

  useEffect(() => {
    if (!open) return undefined;

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      buttonRef.current?.focus();
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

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
