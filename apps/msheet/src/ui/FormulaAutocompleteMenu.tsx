import { useCallback, useEffect, useRef, type RefObject } from "react";
import { createPortal } from "react-dom";
import type { DisplayLanguageSetting } from "./display-language";
import { resolveDisplayLanguage } from "./display-language";
import type { FormulaAutocompleteResult } from "./spreadsheet-ui-session";
import { getUiMessage } from "./ui-messages";
import {
  FLOATING_OVERLAY_OFFSET,
  FLOATING_OVERLAY_VIEWPORT_PADDING,
  getFloatingOverlayAnchorMetrics,
  getFloatingOverlayLeft,
  useFloatingOverlayLayout,
  type FloatingOverlayLayout,
  type FloatingOverlayPlacement,
} from "./use-floating-overlay-layout";

const MENU_WIDTH = 360;
const MENU_MAX_HEIGHT = 256;
const OPTION_HEIGHT = 48;

export type FormulaAutocompleteMenuPlacement = FloatingOverlayPlacement;

interface FormulaAutocompleteMenuProps {
  anchorRef: RefObject<HTMLElement | null>;
  result: Readonly<Omit<FormulaAutocompleteResult, "suggestions">> & {readonly suggestions: readonly FormulaAutocompleteResult["suggestions"][number][]} | null;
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
  const { availableAbove, availableBelow, rect } = getFloatingOverlayAnchorMetrics(anchor);
  const width = Math.min(MENU_WIDTH, Math.max(220, window.innerWidth - (FLOATING_OVERLAY_VIEWPORT_PADDING * 2)));
  const contentHeight = Math.min(
    MENU_MAX_HEIGHT,
    Math.max(OPTION_HEIGHT + 8, suggestionCount * OPTION_HEIGHT + 8),
  );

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
): FloatingOverlayLayout {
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
    (renderAbove ? availableAbove : availableBelow) - FLOATING_OVERLAY_OFFSET,
  );
  const maxHeight = Math.max(
    Math.min(contentHeight, OPTION_HEIGHT + 8),
    Math.min(MENU_MAX_HEIGHT, availableInDirection),
  );
  const menuHeight = Math.min(contentHeight, maxHeight);
  const left = getFloatingOverlayLeft(rect, width);
  const top = renderAbove
    ? Math.max(FLOATING_OVERLAY_VIEWPORT_PADDING, rect.top - menuHeight - FLOATING_OVERLAY_OFFSET)
    : Math.min(
        window.innerHeight - menuHeight - FLOATING_OVERLAY_VIEWPORT_PADDING,
        rect.bottom + FLOATING_OVERLAY_OFFSET,
      );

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
  switch (kind) {
    case "function":
      return getUiMessage(uiLanguage, "autocomplete.function");
    case "table":
      return getUiMessage(uiLanguage, "autocomplete.table");
    case "tableColumn":
      return getUiMessage(uiLanguage, "autocomplete.column");
    case "structuredReference":
      return getUiMessage(uiLanguage, "autocomplete.reference");
    case "name":
      return getUiMessage(uiLanguage, "autocomplete.name");
  }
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
  const menuRef = useRef<HTMLDivElement>(null);
  const placementRef = useRef<FormulaAutocompleteMenuPlacement | null>(null);
  const resetPlacement = useCallback(() => {
    placementRef.current = null;
    onPlacementChange?.(null);
  }, [onPlacementChange]);
  const computeLayout = useCallback((anchor: HTMLElement) => {
    if (!result) return null;
    if (placementRef.current === null) {
      placementRef.current = getPreferredPlacement(anchor, result.suggestions.length);
    }
    onPlacementChange?.(placementRef.current);
    return computeMenuLayout(anchor, result.suggestions.length, placementRef.current);
  }, [onPlacementChange, result]);
  const layout = useFloatingOverlayLayout({
    anchorRef,
    computeLayout,
    enabled: visible && Boolean(result),
    onHidden: resetPlacement,
  });

  useEffect(() => {
    if (!visible || !result) {
      placementRef.current = null;
      return;
    }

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
