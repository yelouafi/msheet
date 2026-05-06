import {
  useCallback,
  useEffect,
  useId,
  useRef,
  useState,
  type Dispatch,
  type ReactNode,
  type RefObject,
  type SetStateAction,
} from "react";
import { ChevronDownIcon } from "./icons";
import { normalizeDocumentColor } from "./spreadsheet-ui-session";
import {
  FLOATING_OVERLAY_OFFSET,
  getFloatingOverlayLeft,
  useFloatingOverlayLayout,
  type FloatingOverlayLayout,
} from "./use-floating-overlay-layout";

const COLOR_PRESET_ROWS: string[][] = [
  ["#ffffff", "#d7e3fc", "#fce8e6", "#feefe3", "#fff4c2", "#d7f4df", "#d7f0f8", "#e7e3fd", "#fce7f3"],
  ["#d0d4dc", "#a8c7fa", "#f6aea9", "#fbc28b", "#fdd663", "#a8e6c3", "#9adbe8", "#c5b8ff", "#f6b8da"],
  ["#9aa0ac", "#669df6", "#f28b82", "#ff8a50", "#fbbc04", "#34a853", "#46bdc6", "#9c7cf7", "#e84298"],
  ["#5f6368", "#4285f4", "#ea4335", "#ff6d01", "#d69200", "#0f9d58", "#0097a7", "#7e57c2", "#c2185b"],
  ["#000000", "#174ea6", "#a50e0e", "#b23c17", "#8d6600", "#0b8043", "#006c7a", "#5b2ab9", "#8e2457"],
];

const COLOR_PRESETS = COLOR_PRESET_ROWS.flat();
const COLOR_PRESET_SET = new Set(COLOR_PRESETS);
const COLOR_MENU_WIDTH = 300;

function useDismissibleColorMenu<T extends HTMLElement>(
  open: boolean,
  rootRef: RefObject<T | null>,
  setOpen: Dispatch<SetStateAction<boolean>>,
) {
  useEffect(() => {
    if (!open) return;

    const handlePointerDown = (event: PointerEvent) => {
      if (rootRef.current?.contains(event.target as Node)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") setOpen(false);
    };

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open, rootRef, setOpen]);
}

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
}: {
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
  customColors: string[];
  icon: ReactNode;
  placement?: "bottom" | "top";
  onChange: (color: string | undefined) => void;
  onRememberCustomColor: (color: string) => void;
}) {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const moreColorsInputRef = useRef<HTMLInputElement>(null);
  const menuId = useId();
  const normalizedColor = normalizeDocumentColor(color);
  useDismissibleColorMenu(open, rootRef, setOpen);
  const computeMenuLayout = useCallback(
    (anchor: HTMLElement) => getColorMenuLayout(anchor, placement),
    [placement],
  );
  const menuLayout = useFloatingOverlayLayout({
    anchorRef: rootRef,
    computeLayout: computeMenuLayout,
    enabled: open,
  });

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
    <div ref={rootRef} className="relative">
      <button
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
        <div
          id={menuId}
          role="menu"
          aria-label={menuLabel}
          className="fixed z-40 rounded-xl border border-gray-200 bg-white p-2.5 shadow-[0_18px_40px_rgba(15,23,42,0.16)]"
          style={{
            left: `${menuLayout.left}px`,
            top: `${menuLayout.top}px`,
            transform: placement === "top" ? "translateY(-100%)" : undefined,
            width: `${menuLayout.width}px`,
          }}
        >
          <ColorSwatchGrid
            colors={COLOR_PRESETS}
            selectedColor={normalizedColor}
            getSwatchAriaLabel={getSwatchAriaLabel}
            onSelect={(nextColor) => {
              onChange(nextColor);
              setOpen(false);
            }}
          />
          {customColors.length > 0 ? (
            <>
              <div className="mt-2.5 text-[12px] font-medium text-gray-700">{customColorsLabel}</div>
              <div className="mt-1.5">
                <ColorSwatchGrid
                  colors={customColors}
                  selectedColor={normalizedColor}
                  getSwatchAriaLabel={getSwatchAriaLabel}
                  onSelect={(nextColor) => {
                    onChange(nextColor);
                    setOpen(false);
                  }}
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
              if (!COLOR_PRESET_SET.has(nextColor)) {
                onRememberCustomColor(nextColor);
              }
              onChange(nextColor);
              setOpen(false);
            }}
          />
          <button
            type="button"
            className="mt-2.5 flex items-center gap-2 rounded-md px-1 py-1 text-[13px] text-gray-700 hover:bg-gray-100 hover:text-gray-900"
            onClick={() => {
              onChange(undefined);
              setOpen(false);
            }}
          >
            <ResetColorIcon />
            <span>{resetLabel}</span>
          </button>
        </div>
      ) : null}
    </div>
  );
}

function ColorSwatchGrid({
  colors,
  selectedColor,
  getSwatchAriaLabel,
  onSelect,
}: {
  colors: string[];
  selectedColor: string | undefined;
  getSwatchAriaLabel: (color: string) => string;
  onSelect: (color: string) => void;
}) {
  return (
    <div className="grid grid-cols-9 gap-[5px]">
      {colors.map((value) => {
        const color = normalizeDocumentColor(value);
        if (!color) return null;
        const selected = color === selectedColor;
        return (
          <button
            key={color}
            type="button"
            role="menuitemradio"
            aria-checked={selected}
            aria-label={getSwatchAriaLabel(color)}
            className={`h-[26px] w-[26px] rounded-full transition-transform hover:scale-[1.04] ${
              selected ? "ring-2 ring-blue-300 ring-offset-2" : ""
            } ${color === "#ffffff" ? "border border-gray-200" : ""}`}
            style={{ backgroundColor: color }}
            onClick={() => onSelect(color)}
          />
        );
      })}
    </div>
  );
}

function ResetColorIcon() {
  return (
    <span className="relative flex h-5 w-5 items-center justify-center rounded border border-gray-300 bg-white">
      <span
        className="absolute inset-[1px] rounded-sm bg-white"
        aria-hidden="true"
      />
      <span
        className="absolute inset-x-[2px] top-1/2 h-[1.5px] -rotate-45 rounded-full bg-blue-600"
        aria-hidden="true"
      />
      <span
        className="absolute inset-y-[2px] right-[5px] w-[1.5px] rotate-45 rounded-full bg-blue-600"
        aria-hidden="true"
      />
    </span>
  );
}
