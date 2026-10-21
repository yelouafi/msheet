import {
  useCallback,
  useId,
  useRef,
  useState,
  type ReactNode,
} from "react";
import { ColorPickerMenu, type ColorPickerChangeResult } from "./color-picker-menu";
import { ChevronDownIcon } from "./icons";
import { normalizeDocumentColor } from "./spreadsheet-ui-session";
import { useDismissibleLayer } from "./use-dismissible-layer";
import type {ColorPickerTheme} from "./color-picker-theme";
import {
  FLOATING_OVERLAY_OFFSET,
  getFloatingOverlayLeft,
  useFloatingOverlayLayout,
  type FloatingOverlayLayout,
} from "./use-floating-overlay-layout";

const COLOR_MENU_WIDTH = 300;

function getColorMenuLayout(
  anchor: HTMLElement,
  placement: "bottom" | "top",
): FloatingOverlayLayout {
  const rect = anchor.getBoundingClientRect();
  const left = getFloatingOverlayLeft(rect, COLOR_MENU_WIDTH);
  const top = placement === "top"
    ? rect.top - FLOATING_OVERLAY_OFFSET
    : rect.bottom + FLOATING_OVERLAY_OFFSET;

  return {
    left,
    top,
    width: COLOR_MENU_WIDTH,
  };
}

export function ColorPickerButton({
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
  placement?: "bottom" | "top";
  onChange: (color: string | undefined) => ColorPickerChangeResult;
  onRememberCustomColor: (color: string) => ColorPickerChangeResult;
}) {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const normalizedColor = theme ? theme.model.rgbSelection : normalizeDocumentColor(color);
  const triggerRef = useRef<HTMLButtonElement>(null);
  useDismissibleLayer({ open, rootRef, setOpen, restoreFocusRef: theme ? triggerRef : undefined });
  const computeMenuLayout = useCallback(
    (anchor: HTMLElement) => getColorMenuLayout(anchor, placement),
    [placement],
  );
  const menuLayout = useFloatingOverlayLayout({
    anchorRef: rootRef,
    computeLayout: computeMenuLayout,
    enabled: open,
  });

  return (
    <div ref={rootRef} className="relative">
      <button
        ref={triggerRef}
        type="button"
        className={`flex h-[26px] min-w-[28px] items-center justify-center gap-1 rounded px-2 text-[13px] ${
          normalizedColor ? "bg-gray-200" : "hover:bg-gray-200 active:bg-gray-300"
        } ${normalizedColor ? "hover:bg-gray-200 active:bg-gray-300" : ""}`}
        onClick={() => setOpen((value) => !value)}
        title={title}
        aria-label={title}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        {icon}
        <ChevronDownIcon />
      </button>
      {open && menuLayout ? (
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
          placement={placement}
          layout={menuLayout}
          onChange={onChange}
          theme={theme}
          onClose={() => {setOpen(false); if (theme) triggerRef.current?.focus();}}
          onRememberCustomColor={onRememberCustomColor}
        />
      ) : null}
    </div>
  );
}
