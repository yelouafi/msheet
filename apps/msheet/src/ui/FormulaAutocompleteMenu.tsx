import { useEffect, useLayoutEffect, useRef, useState, type RefObject } from "react";
import { createPortal } from "react-dom";
import type { FormulaAutocompleteResult } from "@msheet/workbook/formula/autocomplete";
import type { DisplayLanguageSetting } from "./display-language";
import { resolveDisplayLanguage } from "./display-language";
import { getUiMessage } from "./ui-i18n";

const MENU_WIDTH = 360;
const MENU_OFFSET = 4;
const MENU_MAX_HEIGHT = 256;
const VIEWPORT_PADDING = 8;
const OPTION_HEIGHT = 48;

interface MenuLayout {
  left: number;
  top: number;
  width: number;
  maxHeight: number;
}

export type FormulaAutocompleteMenuPlacement = "above" | "below";

interface FormulaAutocompleteMenuProps {
  anchorRef: RefObject<HTMLElement | null>;
  result: FormulaAutocompleteResult | null;
  activeIndex: number;
  visible: boolean;
  displayLanguage?: DisplayLanguageSetting;
  onHover: (index: number) => void;
  onSelect: (index: number) => void;
  onPlacementChange?: (placement: FormulaAutocompleteMenuPlacement | null) => void;
}

function getMenuMetrics(anchor: HTMLElement, suggestionCount: number): {
  rect: DOMRect;
  width: number;
  contentHeight: number;
  availableBelow: number;
  availableAbove: number;
} {
  const rect = anchor.getBoundingClientRect();
  const width = Math.min(MENU_WIDTH, Math.max(220, window.innerWidth - (VIEWPORT_PADDING * 2)));
  const contentHeight = Math.min(
    MENU_MAX_HEIGHT,
    Math.max(OPTION_HEIGHT + 8, suggestionCount * OPTION_HEIGHT + 8),
  );
  const availableBelow = Math.max(0, window.innerHeight - rect.bottom - VIEWPORT_PADDING);
  const availableAbove = Math.max(0, rect.top - VIEWPORT_PADDING);

  return {
    rect,
    width,
    contentHeight,
    availableBelow,
    availableAbove,
  };
}

function getPreferredPlacement(anchor: HTMLElement, suggestionCount: number): FormulaAutocompleteMenuPlacement {
  const { contentHeight, availableBelow, availableAbove } = getMenuMetrics(anchor, suggestionCount);
  return availableBelow < Math.min(contentHeight, 160) && availableAbove > availableBelow
    ? "above"
    : "below";
}

function computeMenuLayout(
  anchor: HTMLElement,
  suggestionCount: number,
  placement: FormulaAutocompleteMenuPlacement,
): MenuLayout {
  const {
    rect,
    width,
    contentHeight,
    availableBelow,
    availableAbove,
  } = getMenuMetrics(anchor, suggestionCount);
  const renderAbove = placement === "above";
  const availableInDirection = Math.max(
    0,
    (renderAbove ? availableAbove : availableBelow) - MENU_OFFSET,
  );
  const maxHeight = Math.max(
    Math.min(contentHeight, OPTION_HEIGHT + 8),
    Math.min(MENU_MAX_HEIGHT, availableInDirection),
  );
  const menuHeight = Math.min(contentHeight, maxHeight);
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

function getSuggestionKindLabel(
  kind: FormulaAutocompleteResult["suggestions"][number]["kind"],
  displayLanguage?: DisplayLanguageSetting,
): string {
  const uiLanguage = resolveDisplayLanguage({ displayLanguage });
  return getUiMessage(uiLanguage, kind === "function" ? "autocomplete.function" : "autocomplete.name");
}

export function FormulaAutocompleteMenu({
  anchorRef,
  result,
  activeIndex,
  visible,
  displayLanguage,
  onHover,
  onSelect,
  onPlacementChange,
}: FormulaAutocompleteMenuProps) {
  const [layout, setLayout] = useState<MenuLayout | null>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const placementRef = useRef<FormulaAutocompleteMenuPlacement | null>(null);

  useLayoutEffect(() => {
    if (!visible || !result || typeof window === "undefined") {
      placementRef.current = null;
      setLayout(null);
      onPlacementChange?.(null);
      return;
    }

    const updateLayout = () => {
      const anchor = anchorRef.current;
      if (!anchor) {
        setLayout(null);
        return;
      }
      if (placementRef.current === null) {
        placementRef.current = getPreferredPlacement(anchor, result.suggestions.length);
      }
      onPlacementChange?.(placementRef.current);
      setLayout(computeMenuLayout(anchor, result.suggestions.length, placementRef.current));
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
  }, [anchorRef, onPlacementChange, result, visible]);

  useEffect(() => {
    if (!visible || !result) return;

    requestAnimationFrame(() => {
      const selected = menuRef.current?.querySelector<HTMLElement>('[role="option"][aria-selected="true"]');
      if (selected && typeof selected.scrollIntoView === "function") {
        selected.scrollIntoView({ block: "nearest" });
      }
    });
  }, [activeIndex, result, visible]);

  if (!visible || !result || !layout || typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      ref={menuRef}
      data-testid="formula-autocomplete-menu"
      role="listbox"
      aria-label={getUiMessage(resolveDisplayLanguage({ displayLanguage }), "autocomplete.suggestions")}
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
            <span className="min-w-0 flex-1">
              <span className="flex items-center gap-2">
                <span className="truncate font-medium">{suggestion.label}</span>
                <span className="shrink-0 text-[11px] text-gray-400">
                  {getSuggestionKindLabel(suggestion.kind, displayLanguage)}
                </span>
              </span>
              {suggestion.detail ? (
                <span className="block truncate text-[11px] text-gray-400">{suggestion.detail}</span>
              ) : null}
            </span>
          </button>
        );
      })}
    </div>,
    document.body,
  );
}
