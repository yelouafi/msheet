import { useEffect, useLayoutEffect, useRef, useState, type RefObject } from "react";
import { createPortal } from "react-dom";
import type { DisplayLanguageSetting } from "./display-language";
import { resolveDisplayLanguage } from "./display-language";
import type { FormulaAutocompleteResult } from "./spreadsheet-ui-session";
import { getUiMessage } from "./ui-messages";
import { placeAnchored, type PlacementSize } from "./kit/placement";
import { useAnchorTracking } from "./kit/use-anchor-tracking";

const MENU_WIDTH = 360;
const MENU_MIN_WIDTH = 220;
const MENU_MAX_HEIGHT = 256;
const OPTION_HEIGHT = 48;
const VIEWPORT_PADDING = 8;

export type FormulaAutocompleteMenuPlacement = "above" | "below";

/** Where a formula assist surface sits: kit placement only, since focus stays in the editor (IME, aria-activedescendant). */
export interface FormulaAssistLayout {
  left: number;
  top: number;
  width: number;
  maxHeight?: number;
}

/** A formula assist surface's width: its preferred width, narrowed to the viewport. */
export function getFormulaAssistWidth(preferred: number, viewport: PlacementSize): number {
  return Math.min(preferred, Math.max(MENU_MIN_WIDTH, viewport.width - VIEWPORT_PADDING * 2));
}

const viewportSize = (): PlacementSize => ({width: window.innerWidth, height: window.innerHeight});
const contentHeight = (suggestionCount: number) => Math.min(MENU_MAX_HEIGHT, Math.max(OPTION_HEIGHT + 8, suggestionCount * OPTION_HEIGHT + 8));

/**
 * The side the menu opens on when it appears: above when fewer than min(content, 160)px fit below and above has more
 * room. It then keeps that side while it stays open, so it does not jump as suggestions change.
 */
export function getFormulaAutocompleteSide(anchor: DOMRectReadOnly, suggestionCount: number, viewport: PlacementSize): FormulaAutocompleteMenuPlacement {
  const width = getFormulaAssistWidth(MENU_WIDTH, viewport);
  return placeAnchored({anchor, size: {width, height: Math.min(contentHeight(suggestionCount), 160)}, viewport}).side === "top" ? "above" : "below";
}

/** The menu on its kept side; at least one suggestion stays visible however little room there is. */
export function getFormulaAutocompleteLayout(anchor: DOMRectReadOnly, suggestionCount: number, side: FormulaAutocompleteMenuPlacement, viewport: PlacementSize): FormulaAssistLayout {
  const width = getFormulaAssistWidth(MENU_WIDTH, viewport), height = contentHeight(suggestionCount);
  const placed = placeAnchored({anchor, size: {width, height}, viewport, side: side === "above" ? "top" : "bottom", flip: false});
  const maxHeight = Math.max(Math.min(height, OPTION_HEIGHT + 8), Math.min(MENU_MAX_HEIGHT, placed.maxHeight));
  // The one-suggestion minimum may exceed the room on the kept side: stay inside the viewport then.
  const menuHeight = Math.min(height, maxHeight);
  const top = side === "above" ? Math.max(VIEWPORT_PADDING, anchor.top - 4 - menuHeight) : Math.min(viewport.height - menuHeight - VIEWPORT_PADDING, placed.top);
  return {left: placed.left, top, width, maxHeight};
}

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
  const [layout, setLayout] = useState<FormulaAssistLayout | null>(null);
  const enabled = visible && Boolean(result);
  const update = () => {
    const anchor = anchorRef.current;
    if (!anchor || !result) {setLayout(null); return;}
    const rect = anchor.getBoundingClientRect(), viewport = viewportSize();
    placementRef.current ??= getFormulaAutocompleteSide(rect, result.suggestions.length, viewport);
    onPlacementChange?.(placementRef.current);
    setLayout(getFormulaAutocompleteLayout(rect, result.suggestions.length, placementRef.current, viewport));
  };
  useAnchorTracking(update, {enabled, anchorRef});
  // New suggestions change the height; hiding forgets the side, so the next appearance chooses it again.
  useLayoutEffect(() => {
    if (enabled) {update(); return;}
    setLayout(null);
    placementRef.current = null;
    onPlacementChange?.(null);
  }, [enabled, result, anchorRef, onPlacementChange]);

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
      className="fixed z-(--layer-popover) overflow-y-auto rounded-md border border-border-strong bg-surface py-1 shadow-popover"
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
            className={`flex w-full items-center justify-between px-3 py-2 text-left text-body ${
              isActive ? "bg-accent-subtle text-accent-hover" : "text-fg-secondary hover:bg-surface-muted"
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
                <span className="shrink-0 text-caption text-fg-muted">
                  {getSuggestionKindLabel(suggestion.kind, displayLanguage)}
                </span>
              </span>
              {suggestion.detail ? (
                <span className="block truncate text-caption text-fg-muted">{suggestion.detail}</span>
              ) : null}
            </span>
          </button>
        );
      })}
    </div>,
    document.body,
  );
}
