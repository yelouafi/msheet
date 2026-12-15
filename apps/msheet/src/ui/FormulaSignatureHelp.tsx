import {
  useLayoutEffect,
  useState,
  type RefObject,
} from "react";
import { createPortal } from "react-dom";
import { getFormulaAssistWidth, type FormulaAssistLayout, type FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";
import type { DisplayLanguageSetting } from "./display-language";
import {
  FormulaSignatureHelpContent,
  getFormulaSignatureHelpContentHeight,
} from "./formula-signature-help-content";
import type { FormulaSignatureHelpResult } from "./spreadsheet-ui-session";
import { placeAnchored, type PlacementSize } from "./kit/placement";
import { useAnchorTracking } from "./kit/use-anchor-tracking";

const HELP_MAX_WIDTH = 520;
const VIEWPORT_PADDING = 8;

interface FormulaSignatureHelpProps {
  anchorRef: RefObject<HTMLElement | null>;
  help: FormulaSignatureHelpResult | null;
  visible: boolean;
  preferredPlacement?: FormulaAutocompleteMenuPlacement | null;
  argumentSeparator?: string;
  displayLanguage?: DisplayLanguageSetting;
  activeOptionIndex?: number;
  onHoverOption?: (index: number) => void;
  onSelectOption?: (value: string) => void;
}

/**
 * Signature help on the autocomplete menu's side when it fits there, otherwise below unless above has more room (kit
 * placement; focus stays in the editor). Content taller than the room stays inside the viewport.
 */
export function getFormulaSignatureHelpLayout(anchor: DOMRectReadOnly, contentHeight: number, preferred: FormulaAutocompleteMenuPlacement | null, viewport: PlacementSize): FormulaAssistLayout {
  const width = getFormulaAssistWidth(HELP_MAX_WIDTH, viewport);
  const placed = placeAnchored({anchor, size: {width, height: contentHeight}, viewport, side: preferred === "above" ? "top" : "bottom"});
  const top = placed.side === "bottom" ? Math.min(viewport.height - contentHeight - VIEWPORT_PADDING, placed.top) : placed.top;
  return { left: placed.left, top, width };
}

export function FormulaSignatureHelp({
  anchorRef,
  help,
  visible,
  preferredPlacement = null,
  argumentSeparator = ",",
  displayLanguage,
  activeOptionIndex = -1,
  onHoverOption,
  onSelectOption,
}: FormulaSignatureHelpProps) {
  const [layout, setLayout] = useState<FormulaAssistLayout | null>(null);
  const enabled = visible && Boolean(help);
  const update = () => {
    const anchor = anchorRef.current;
    setLayout(anchor && help ? getFormulaSignatureHelpLayout(anchor.getBoundingClientRect(), getFormulaSignatureHelpContentHeight(help), preferredPlacement,
      {width: window.innerWidth, height: window.innerHeight}) : null);
  };
  useAnchorTracking(update, {enabled, anchorRef});
  useLayoutEffect(() => {
    if (enabled) update();
    else setLayout(null);
  }, [enabled, help, preferredPlacement, anchorRef]);

  if (!visible || !help || !layout || typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      data-testid="formula-signature-help"
      role="note"
      aria-label="Function signature"
      className="fixed z-(--layer-popover) max-w-[520px] rounded-md border border-border-strong bg-surface px-3 py-2 text-control leading-5 text-fg-secondary shadow-popover"
      style={{
        left: `${layout.left}px`,
        top: `${layout.top}px`,
        width: `${layout.width}px`,
      }}
    >
      <FormulaSignatureHelpContent
        activeOptionIndex={activeOptionIndex}
        argumentSeparator={argumentSeparator}
        displayLanguage={displayLanguage}
        help={help}
        onHoverOption={onHoverOption}
        onSelectOption={onSelectOption}
      />
    </div>,
    document.body,
  );
}
