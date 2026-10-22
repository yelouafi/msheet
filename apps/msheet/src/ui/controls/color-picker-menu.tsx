import { useEffect, useRef, useState } from "react";
import {
  COLOR_PRESET_SET,
  COLOR_PRESETS,
  ResetColorIcon,
} from "./color-picker-primitives";
import { normalizeDocumentColor } from "../spreadsheet-ui-session";
import {ThemeColorSwatches, type ColorPickerTheme} from "./color-picker-theme";
import type {ColorSpec} from "../spreadsheet-ui-session";
import {SwatchGrid} from "../kit/SwatchGrid";

const normalizedColors = (colors: readonly string[]) => colors.flatMap(color => {const normalized = normalizeDocumentColor(color); return normalized ? [normalized] : [];});

export type ColorPickerChangeResult = void | boolean | Promise<void | boolean>;

interface ColorPickerMenuProps {
  theme?: ColorPickerTheme;
  id: string;
  menuLabel: string;
  getSwatchAriaLabel: (color: string) => string;
  moreColorsInputLabel: string;
  moreColorsLabel: string;
  customColorsLabel: string;
  resetLabel: string;
  moreColorsInputTestId: string;
  normalizedColor: string | undefined;
  defaultColor: string;
  customColors: readonly string[];
  onChange: (color: string | undefined) => ColorPickerChangeResult;
  onClose: () => void;
  onRememberCustomColor: (color: string) => ColorPickerChangeResult;
}

export function ColorPickerMenu({
  id,
  menuLabel,
  getSwatchAriaLabel,
  moreColorsInputLabel,
  moreColorsLabel,
  customColorsLabel,
  resetLabel,
  moreColorsInputTestId,
  normalizedColor,
  defaultColor,
  customColors,
  onChange,
  onClose,
  onRememberCustomColor,
  theme,
}: ColorPickerMenuProps) {
  const moreColorsInputRef = useRef<HTMLInputElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const [rgbDraft, setRgbDraft] = useState(theme?.model.preview ?? defaultColor);
  useEffect(() => {
    if (theme) (menuRef.current?.querySelector<HTMLButtonElement>('[aria-checked="true"]')
      ?? menuRef.current?.querySelector<HTMLButtonElement>('button'))?.focus();
  }, []);

  const pending = useRef(false);
  const lifetime = useRef(0);
  useEffect(() => {
    lifetime.current++;
    return () => {lifetime.current++;};
  }, []);
  const [error, setError] = useState<string>();
  const selectColor = async (nextColor: ColorSpec | undefined, remember = false) => {
    if (pending.current) return;
    const submittedLifetime = lifetime.current;
    const isCurrent = () => lifetime.current === submittedLifetime;
    pending.current = true; setError(undefined);
    try {
      // Apply the revision-bound edit before the palette mutation advances the
      // workbook revision. The picker remains open if the edit is rejected.
      if (typeof nextColor === "object" && theme) await theme.onChange(nextColor);
      else await onChange(nextColor as string | undefined);
      if (!isCurrent()) return;
      if (remember && typeof nextColor === "string") await onRememberCustomColor(nextColor);
      if (isCurrent()) onClose();
    } catch (error) {if (isCurrent()) setError(error instanceof Error ? error.message : String(error));}
    finally {if (isCurrent()) pending.current = false;}
  };

  const openMoreColors = () => {
    const input = moreColorsInputRef.current;
    if (!input) return;

    if ("showPicker" in input && typeof input.showPicker === "function") {
      try {
        input.showPicker();
        return;
      } catch {
        // Fall back to click() when showPicker is unavailable or blocked.
      }
    }

    input.click();
  };

  // The enclosing Popover places the picker and handles Escape and outside presses.
  return (
    <div
      ref={menuRef}
      id={id}
      role="menu"
      aria-label={menuLabel}
      className="p-2.5"
      onKeyDown={event => {
        if (!theme || !["ArrowDown", "ArrowUp", "ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key) || event.target instanceof HTMLInputElement) return;
        event.preventDefault(); event.stopPropagation();
        const items = Array.from(menuRef.current!.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'));
        const index = items.indexOf(document.activeElement as HTMLButtonElement);
        const delta = event.key === "ArrowDown" ? 12 : event.key === "ArrowUp" ? -12 : event.key === "ArrowLeft" ? -1 : 1;
        items[event.key === "Home" ? 0 : event.key === "End" ? items.length - 1 : (index + delta + items.length) % items.length]?.focus();
      }}
    >
      {error ? <p role="alert" className="mb-2 text-xs text-red-700">{error}</p> : null}
      {theme ? <ThemeColorSwatches theme={theme} select={color => void selectColor(color)} /> : null}
      <SwatchGrid role="menuitemradio" colors={normalizedColors(COLOR_PRESETS)} selected={normalizedColor}
        label={getSwatchAriaLabel} onSelect={color => void selectColor(color)} />
      {customColors.length > 0 ? (
        <>
          <div className="mt-2.5 text-[12px] font-medium text-gray-700">{customColorsLabel}</div>
          <div className="mt-1.5">
            <SwatchGrid role="menuitemradio" colors={normalizedColors(customColors)} selected={normalizedColor}
              label={getSwatchAriaLabel} onSelect={color => void selectColor(color)} />
          </div>
        </>
      ) : null}
      {theme ? <form className="mt-3 flex items-center gap-2" onSubmit={event => {
        event.preventDefault(); const rgb = normalizeDocumentColor(rgbDraft);
        if (rgb) void selectColor(rgb, !COLOR_PRESET_SET.has(rgb));
      }}>
        <label className="text-xs">{theme.rgbLabel}<input aria-label={theme.rgbLabel} value={rgbDraft}
          aria-invalid={!normalizeDocumentColor(rgbDraft)} onChange={event => setRgbDraft(event.target.value)}
          className="mt-1 w-full rounded border p-1 font-mono" /></label>
        <button type="submit" disabled={!normalizeDocumentColor(rgbDraft)} className="rounded border px-2 py-1 text-xs">{theme.applyLabel}</button>
      </form> : null}
      {theme && !normalizeDocumentColor(rgbDraft) ? <p role="alert" className="mt-1 text-xs text-red-700">{theme.invalidLabel}</p> : null}
      <button
        type="button"
        className="mt-3 text-left text-[13px] font-medium text-gray-800 hover:text-gray-950"
        onClick={openMoreColors}
      >
        {moreColorsLabel}
      </button>
      <input
        ref={moreColorsInputRef}
        aria-label={moreColorsInputLabel}
        data-testid={moreColorsInputTestId}
        type="color"
        tabIndex={-1}
        className="sr-only"
        value={normalizedColor ?? defaultColor}
        onChange={(event) => {
          const nextColor = normalizeDocumentColor(event.target.value);
          if (!nextColor) return;
          void selectColor(nextColor, !COLOR_PRESET_SET.has(nextColor));
        }}
      />
      <button
        type="button"
        className="mt-2.5 flex items-center gap-2 rounded-md px-1 py-1 text-[13px] text-gray-700 hover:bg-gray-100 hover:text-gray-900"
        onClick={() => selectColor(undefined)}
      >
        <ResetColorIcon />
        <span>{resetLabel}</span>
      </button>
    </div>
  );
}
