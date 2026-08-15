import {
  useEffect,
  useState,
} from "react";
import {
  normalizeFormatFontSizeDraft,
  toFormatFontSizeValue,
} from "./format-control-utils";
import {
  MAX_CELL_FONT_SIZE,
  MIN_CELL_FONT_SIZE,
} from "./spreadsheet-ui-session";
import { FormatShortcutButton } from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";

interface FontSizeControlsProps {
  value: number;
  onChange: (value: number | undefined) => void;
}

export function FontSizeControls({
  value,
  onChange,
}: FontSizeControlsProps) {
  const { t } = useUiStrings();
  const [draft, setDraft] = useState(String(value));

  useEffect(() => {
    setDraft(String(value));
  }, [value]);

  const commitDraft = () => {
    const normalized = normalizeFormatFontSizeDraft(draft);
    if (normalized === undefined) {
      setDraft(String(value));
      return;
    }
    onChange(toFormatFontSizeValue(normalized));
  };

  const decrement = () => {
    onChange(toFormatFontSizeValue(value - 1));
  };

  const increment = () => {
    onChange(toFormatFontSizeValue(value + 1));
  };

  return (
    <div className="flex items-center gap-1">
      <FormatShortcutButton
        title={t("toolbar.fontSize.decrease")}
        onClick={decrement}
        disabled={value <= MIN_CELL_FONT_SIZE}
      >
        <span className="text-[20px] leading-none">-</span>
      </FormatShortcutButton>
      <input
        aria-label={t("toolbar.fontSize.label")}
        title={t("toolbar.fontSize.label")}
        inputMode="numeric"
        className="h-[28px] w-[44px] rounded-md border border-gray-300 bg-white px-1 text-center text-[13px] text-gray-700 outline-none transition-colors focus:border-blue-500 focus:ring-1 focus:ring-blue-500"
        value={draft}
        onChange={(event) => {
          const next = event.target.value.replace(/[^\d]/g, "");
          setDraft(next);
        }}
        onBlur={commitDraft}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            commitDraft();
            event.currentTarget.blur();
          } else if (event.key === "Escape") {
            setDraft(String(value));
            event.currentTarget.blur();
          }
        }}
      />
      <FormatShortcutButton
        title={t("toolbar.fontSize.increase")}
        onClick={increment}
        disabled={value >= MAX_CELL_FONT_SIZE}
      >
        <span className="text-[20px] leading-none">+</span>
      </FormatShortcutButton>
    </div>
  );
}
