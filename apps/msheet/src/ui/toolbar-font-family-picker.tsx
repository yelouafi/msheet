import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import {
  getFormatFontFamilyLabel,
  getFormatFontFamilyOptions,
} from "./format-control-utils";
import { ChevronDownIcon } from "./icons";
import { useDismissibleMenu } from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";

interface FontFamilyPickerProps {
  value: string | undefined;
  onChange: (value: string | undefined) => void;
}

export function FontFamilyPicker({
  value,
  onChange,
}: FontFamilyPickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const options = getFormatFontFamilyOptions(value, t("toolbar.fontFamily.custom"));
  const currentLabel = getFormatFontFamilyLabel(value, t);
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (!open) return;

    requestAnimationFrame(() => {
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
        data-testid="font-family-button"
        title={t("toolbar.fontFamily.label")}
        className={`flex h-[28px] min-w-[132px] max-w-[168px] items-center justify-between gap-2 rounded-md border border-gray-300 bg-white px-3 text-[13px] text-gray-700 transition-colors ${
          open
            ? "bg-gray-100"
            : "hover:bg-gray-50 active:bg-gray-100"
        }`}
        onClick={() => setOpen((next) => !next)}
        aria-label={t("toolbar.fontFamily.current", { label: currentLabel })}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <span
          className="truncate"
          style={value ? { fontFamily: value } : undefined}
        >
          {currentLabel}
        </span>
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          ref={menuRef}
          id={menuId}
          role="menu"
          aria-label={t("toolbar.fontFamily.options")}
          className="absolute left-0 top-full z-40 mt-1.5 max-h-[min(70vh,560px)] w-[260px] overflow-y-auto overscroll-contain rounded-xl border border-gray-200 bg-white p-1.5 shadow-[0_16px_40px_rgba(15,23,42,0.16)]"
        >
          <button
            type="button"
            role="menuitemradio"
            aria-label={t("toolbar.fontFamily.option", { label: t("toolbar.fontFamily.default") })}
            aria-checked={!value}
            className="relative grid w-full grid-cols-[minmax(0,1fr)] items-center rounded-lg py-2 pl-5 pr-2.5 text-left hover:bg-gray-100"
            onClick={() => {
              onChange(undefined);
              setOpen(false);
            }}
          >
            {!value ? (
              <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[14px] text-blue-600" aria-hidden="true">
                {"\u2713"}
              </span>
            ) : null}
            <span className="truncate text-[14px] text-gray-800">{t("toolbar.fontFamily.default")}</span>
          </button>
          <div className="mt-1.5 border-t border-gray-200 pt-1.5">
            {options.map((option) => {
              const selected = option.value === value;
              return (
                <button
                  key={option.value}
                  type="button"
                  role="menuitemradio"
                  aria-label={t("toolbar.fontFamily.option", { label: option.label })}
                  aria-checked={selected}
                  className="relative grid w-full grid-cols-[minmax(0,1fr)] items-center rounded-lg py-2 pl-5 pr-2.5 text-left hover:bg-gray-100"
                  onClick={() => {
                    onChange(option.value);
                    setOpen(false);
                  }}
                >
                  {selected ? (
                    <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[14px] text-blue-600" aria-hidden="true">
                      {"\u2713"}
                    </span>
                  ) : null}
                  <span
                    className="truncate text-[14px] text-gray-800"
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
