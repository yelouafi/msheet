import { useLayoutEffect, useState, type RefObject } from "react";
import { createPortal } from "react-dom";
import type { FormulaAutocompleteResult } from "../engine/formula/autocomplete";

const MENU_WIDTH = 320;
const MENU_OFFSET = 4;
const MENU_MAX_HEIGHT = 256;
const MENU_MIN_HEIGHT = 120;
const VIEWPORT_PADDING = 8;
const OPTION_HEIGHT = 36;

interface MenuLayout {
  left: number;
  top: number;
  width: number;
  maxHeight: number;
}

interface FormulaAutocompleteMenuProps {
  anchorRef: RefObject<HTMLElement | null>;
  result: FormulaAutocompleteResult | null;
  activeIndex: number;
  visible: boolean;
  onHover: (index: number) => void;
  onSelect: (index: number) => void;
}

function computeMenuLayout(anchor: HTMLElement, suggestionCount: number): MenuLayout {
  const rect = anchor.getBoundingClientRect();
  const width = Math.min(MENU_WIDTH, Math.max(220, window.innerWidth - (VIEWPORT_PADDING * 2)));
  const estimatedHeight = Math.min(
    MENU_MAX_HEIGHT,
    Math.max(MENU_MIN_HEIGHT, suggestionCount * OPTION_HEIGHT + 8),
  );
  const availableBelow = Math.max(0, window.innerHeight - rect.bottom - VIEWPORT_PADDING);
  const availableAbove = Math.max(0, rect.top - VIEWPORT_PADDING);
  const renderAbove = availableBelow < Math.min(estimatedHeight, 160) && availableAbove > availableBelow;
  const maxHeight = Math.max(
    Math.min(MENU_MIN_HEIGHT, estimatedHeight),
    Math.min(
      MENU_MAX_HEIGHT,
      (renderAbove ? availableAbove : availableBelow) - MENU_OFFSET,
    ),
  );
  const menuHeight = Math.min(estimatedHeight, maxHeight);
  const left = Math.min(
    window.innerWidth - width - VIEWPORT_PADDING,
    Math.max(VIEWPORT_PADDING, rect.left),
  );
  const top = renderAbove
    ? Math.max(VIEWPORT_PADDING, rect.top - menuHeight - MENU_OFFSET)
    : Math.min(window.innerHeight - menuHeight - VIEWPORT_PADDING, rect.bottom + MENU_OFFSET);

  return {
    left,
    top,
    width,
    maxHeight,
  };
}

export function FormulaAutocompleteMenu({
  anchorRef,
  result,
  activeIndex,
  visible,
  onHover,
  onSelect,
}: FormulaAutocompleteMenuProps) {
  const [layout, setLayout] = useState<MenuLayout | null>(null);

  useLayoutEffect(() => {
    if (!visible || !result || typeof window === "undefined") {
      setLayout(null);
      return;
    }

    const updateLayout = () => {
      const anchor = anchorRef.current;
      if (!anchor) {
        setLayout(null);
        return;
      }
      setLayout(computeMenuLayout(anchor, result.suggestions.length));
    };

    updateLayout();
    window.addEventListener("resize", updateLayout);
    window.addEventListener("scroll", updateLayout, true);

    let resizeObserver: ResizeObserver | null = null;
    if ("ResizeObserver" in window && anchorRef.current) {
      resizeObserver = new ResizeObserver(updateLayout);
      resizeObserver.observe(anchorRef.current);
    }

    return () => {
      window.removeEventListener("resize", updateLayout);
      window.removeEventListener("scroll", updateLayout, true);
      resizeObserver?.disconnect();
    };
  }, [anchorRef, result, visible]);

  if (!visible || !result || !layout || typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      data-testid="formula-autocomplete-menu"
      role="listbox"
      aria-label="Formula suggestions"
      className="fixed z-[60] overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
      style={{
        left: `${layout.left}px`,
        top: `${layout.top}px`,
        width: `${layout.width}px`,
        maxHeight: `${layout.maxHeight}px`,
      }}
    >
      {result.suggestions.map((suggestion, index) => {
        const isActive = index === activeIndex;
        return (
          <button
            key={suggestion.key}
            type="button"
            role="option"
            aria-selected={isActive}
            data-testid={`formula-autocomplete-option-${index}`}
            className={`flex w-full items-center justify-between px-3 py-2 text-left text-[13px] ${
              isActive ? "bg-blue-50 text-blue-700" : "text-gray-700 hover:bg-gray-50"
            }`}
            onMouseDown={(event) => {
              event.preventDefault();
            }}
            onMouseEnter={() => {
              onHover(index);
            }}
            onClick={() => {
              onSelect(index);
            }}
          >
            <span className="font-medium">{suggestion.label}</span>
            <span className="ml-3 shrink-0 text-[11px] text-gray-400">{suggestion.detail}</span>
          </button>
        );
      })}
    </div>,
    document.body,
  );
}
