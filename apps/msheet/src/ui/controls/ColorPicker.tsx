import {
  useCallback,
  useId,
  useRef,
  useState,
  type ReactNode,
} from "react";
import { ColorPickerMenu, type ColorPickerChangeResult } from "./color-picker-menu";
import { ChevronDownIcon } from "../icons";
import { normalizeDocumentColor } from "../spreadsheet-ui-session";
import type {ColorPickerTheme} from "./color-picker-theme";
import { Popover } from "../kit/Popover";

/** A color picker button (preset, custom and optionally theme colors) shared by the toolbar, panels and editors. */
export function ColorPicker({
  title,
  menuLabel,
  getSwatchAriaLabel,
  moreColorsInputLabel,
  moreColorsLabel,
  customColorsLabel,
  resetLabel,
  moreColorsInputTestId,
  color,
  defaultColor,
  customColors,
  icon,
  placement = "bottom",
  onChange,
  onRememberCustomColor,
  theme,
}: {
  theme?: ColorPickerTheme;
  title: string;
  menuLabel: string;
  getSwatchAriaLabel: (color: string) => string;
  moreColorsInputLabel: string;
  moreColorsLabel: string;
  customColorsLabel: string;
  resetLabel: string;
  moreColorsInputTestId: string;
  color: string | undefined;
  defaultColor: string;
  customColors: readonly string[];
  icon: ReactNode;
  /** The preferred side of the trigger; the picker flips when it does not fit. */
  placement?: "bottom" | "top";
  onChange: (color: string | undefined) => ColorPickerChangeResult;
  onRememberCustomColor: (color: string) => ColorPickerChangeResult;
}) {
  const [open, setOpen] = useState(false);
  const menuId = useId();
  const normalizedColor = theme ? theme.model.rgbSelection : normalizeDocumentColor(color);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const close = useCallback(() => setOpen(false), []);

  return (
    <div className="relative">
      <button
        ref={triggerRef}
        type="button"
        className={`flex h-[26px] min-w-[28px] items-center justify-center gap-1 rounded px-2 text-body ${
          normalizedColor ? "bg-surface-active" : "hover:bg-surface-active active:bg-surface-active"
        } ${normalizedColor ? "hover:bg-surface-active active:bg-surface-active" : ""}`}
        onClick={() => setOpen((value) => !value)}
        title={title}
        aria-label={title}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? menuId : undefined}
      >
        {icon}
        <ChevronDownIcon />
      </button>
      {/* Escape, or choosing a color, closes the picker and returns focus to the trigger. */}
      <Popover open={open} anchorRef={triggerRef} onClose={close} side={placement} className="w-75">
        <ColorPickerMenu
          id={menuId}
          menuLabel={menuLabel}
          getSwatchAriaLabel={getSwatchAriaLabel}
          moreColorsInputLabel={moreColorsInputLabel}
          moreColorsLabel={moreColorsLabel}
          customColorsLabel={customColorsLabel}
          resetLabel={resetLabel}
          moreColorsInputTestId={moreColorsInputTestId}
          normalizedColor={normalizedColor}
          defaultColor={defaultColor}
          customColors={customColors}
          onChange={onChange}
          theme={theme}
          onClose={() => {setOpen(false); triggerRef.current?.focus();}}
          onRememberCustomColor={onRememberCustomColor}
        />
      </Popover>
    </div>
  );
}
