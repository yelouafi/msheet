import { useEffect, useRef, useState } from "react";
import {
  COLOR_PRESET_SET,
  COLOR_PRESETS,
  ColorSwatchGrid,
  ResetColorIcon,
} from "./color-picker-primitives";
import { normalizeDocumentColor } from "./spreadsheet-ui-session";
import type { FloatingOverlayLayout } from "./use-floating-overlay-layout";

export type ColorPickerChangeResult = void | boolean | Promise<void | boolean>;

interface ColorPickerMenuProps {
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
  placement: "bottom" | "top";
  layout: FloatingOverlayLayout;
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
  placement,
  layout,
  onChange,
  onClose,
  onRememberCustomColor,
}: ColorPickerMenuProps) {
  const moreColorsInputRef = useRef<HTMLInputElement>(null);

  const pending = useRef(false);
  const lifetime = useRef(0);
  useEffect(() => {
    lifetime.current++;
    return () => {lifetime.current++;};
  }, []);
  const [error, setError] = useState<string>();
  const selectColor = async (nextColor: string | undefined, remember = false) => {
    if (pending.current) return;
    const submittedLifetime = lifetime.current;
    const isCurrent = () => lifetime.current === submittedLifetime;
    pending.current = true; setError(undefined);
    try {
      // Apply the revision-bound edit before the palette mutation advances the
      // workbook revision. The picker remains open if the edit is rejected.
      await onChange(nextColor);
      if (!isCurrent()) return;
      if (remember && nextColor) await onRememberCustomColor(nextColor);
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

  return (
    <div
      id={id}
      role="menu"
      aria-label={menuLabel}
      className="fixed z-40 rounded-xl border border-gray-200 bg-white p-2.5 shadow-[0_18px_40px_rgba(15,23,42,0.16)]"
      style={{
        left: `${layout.left}px`,
        top: `${layout.top}px`,
        transform: placement === "top" ? "translateY(-100%)" : undefined,
        width: `${layout.width}px`,
      }}
    >
      {error ? <p role="alert" className="mb-2 text-xs text-red-700">{error}</p> : null}
      <ColorSwatchGrid
        colors={COLOR_PRESETS}
        selectedColor={normalizedColor}
        getSwatchAriaLabel={getSwatchAriaLabel}
        onSelect={selectColor}
      />
      {customColors.length > 0 ? (
        <>
          <div className="mt-2.5 text-[12px] font-medium text-gray-700">{customColorsLabel}</div>
          <div className="mt-1.5">
            <ColorSwatchGrid
              colors={customColors}
              selectedColor={normalizedColor}
              getSwatchAriaLabel={getSwatchAriaLabel}
              onSelect={selectColor}
            />
          </div>
        </>
      ) : null}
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
