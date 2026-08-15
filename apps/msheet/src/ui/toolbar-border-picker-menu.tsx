import { useState } from "react";
import { BORDER_PRESET_OPTIONS, BORDER_STROKE_OPTIONS } from "./border-options";
import { ChevronDownIcon } from "./icons";
import {
  type BorderLineStyle,
  type BorderPreset,
} from "./spreadsheet-ui-session";
import {
  BorderColorControlIcon,
  BorderPresetIcon,
  BorderStrokePreview,
  BorderThicknessIcon,
} from "./toolbar-border-icons";
import {
  useUiStrings,
  type UiMessageKey,
} from "./ui-i18n";

const BORDER_PRESET_LABEL_KEYS: Record<BorderPreset, UiMessageKey> = {
  all: "toolbar.border.all",
  inner: "toolbar.border.inner",
  horizontal: "toolbar.border.horizontal",
  vertical: "toolbar.border.vertical",
  outer: "toolbar.border.outer",
  left: "toolbar.border.left",
  top: "toolbar.border.top",
  bottom: "toolbar.border.bottom",
  right: "toolbar.border.right",
  none: "toolbar.border.none",
};

const BORDER_STROKE_LABEL_KEYS: Record<string, UiMessageKey> = {
  thin: "toolbar.borderStroke.thin",
  medium: "toolbar.borderStroke.medium",
  thick: "toolbar.borderStroke.thick",
  dotted: "toolbar.borderStroke.dotted",
  dashed: "toolbar.borderStroke.dashed",
  double: "toolbar.borderStroke.double",
};

interface BorderPickerMenuProps {
  id: string;
  color: string;
  width: number;
  lineStyle: BorderLineStyle;
  onColorChange: (color: string) => void;
  onWidthChange: (width: number) => void;
  onLineStyleChange: (lineStyle: BorderLineStyle) => void;
  onApply: (preset: BorderPreset) => void;
  onClose: () => void;
}

export function BorderPickerMenu({
  id,
  color,
  width,
  lineStyle,
  onColorChange,
  onWidthChange,
  onLineStyleChange,
  onApply,
  onClose,
}: BorderPickerMenuProps) {
  const { t } = useUiStrings();
  const [strokeMenuOpen, setStrokeMenuOpen] = useState(false);

  return (
    <div
      id={id}
      role="menu"
      aria-label={t("toolbar.borders.options")}
      className="absolute left-0 top-full z-40 mt-1 flex min-w-[228px] gap-2 rounded-lg border border-gray-300 bg-white p-2 shadow-lg"
    >
      <div className="grid grid-cols-5 gap-1">
        {BORDER_PRESET_OPTIONS.map((option) => {
          const label = t(BORDER_PRESET_LABEL_KEYS[option.value]);
          return (
            <button
              key={option.value}
              type="button"
              role="menuitem"
              aria-label={label}
              title={label}
              className="flex h-8 w-8 items-center justify-center rounded-md text-gray-700 hover:bg-gray-100"
              onClick={() => {
                onApply(option.value);
                setStrokeMenuOpen(false);
                onClose();
              }}
            >
              <BorderPresetIcon preset={option.value} color={color} width={width} />
            </button>
          );
        })}
      </div>
      <div className="w-px self-stretch bg-gray-200" />
      <div className="flex flex-col gap-1">
        <label
          className="relative flex h-8 w-10 cursor-pointer items-center justify-center rounded-md text-gray-700 hover:bg-gray-100"
          title={t("toolbar.borders.color")}
        >
          <BorderColorControlIcon color={color} />
          <input
            aria-label={t("toolbar.borders.color")}
            type="color"
            className="absolute inset-0 h-full w-full cursor-pointer opacity-0"
            value={color}
            onChange={(event) => onColorChange(event.target.value)}
          />
        </label>
        <div className="relative">
          <button
            type="button"
            className="flex h-8 w-10 items-center justify-center rounded-md text-gray-700 hover:bg-gray-100"
            title={t("toolbar.borders.thickness")}
            aria-label={t("toolbar.borders.thickness")}
            aria-haspopup="menu"
            aria-expanded={strokeMenuOpen}
            onClick={() => setStrokeMenuOpen((value) => !value)}
          >
            <div className="flex items-center gap-0.5">
              <BorderThicknessIcon width={width} lineStyle={lineStyle} color={color} />
              <ChevronDownIcon />
            </div>
          </button>
          {strokeMenuOpen ? (
            <div
              role="menu"
              aria-label={t("toolbar.borders.thicknessOptions")}
              className="absolute right-0 top-full z-10 mt-1 w-[118px] rounded-md border border-gray-300 bg-white py-1 shadow-lg"
            >
              {BORDER_STROKE_OPTIONS.map((option) => {
                const selected = option.width === width && option.lineStyle === lineStyle;
                return (
                  <button
                    key={option.value}
                    type="button"
                    role="menuitemradio"
                    aria-checked={selected}
                    aria-label={t(BORDER_STROKE_LABEL_KEYS[option.value])}
                    className="relative flex w-full items-center py-1.5 pl-5 pr-3 text-left text-[12px] text-gray-700 hover:bg-gray-100"
                    onClick={() => {
                      onWidthChange(option.width);
                      onLineStyleChange(option.lineStyle);
                      setStrokeMenuOpen(false);
                    }}
                  >
                    {selected ? (
                      <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[12px] text-blue-600" aria-hidden="true">
                        {"\u2713"}
                      </span>
                    ) : null}
                    <BorderStrokePreview
                      color="#111827"
                      width={option.width}
                      lineStyle={option.lineStyle}
                      className="w-full"
                    />
                  </button>
                );
              })}
            </div>
          ) : null}
        </div>
      </div>
    </div>
  );
}
