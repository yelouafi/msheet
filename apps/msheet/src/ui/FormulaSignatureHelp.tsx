import {
  useCallback,
  type RefObject,
} from "react";
import { createPortal } from "react-dom";
import type { FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";
import type { DisplayLanguageSetting } from "./display-language";
import {
  FormulaSignatureHelpContent,
  getFormulaSignatureHelpContentHeight,
} from "./formula-signature-help-content";
import type { FormulaSignatureHelpResult } from "./spreadsheet-ui-session";
import {
  FLOATING_OVERLAY_OFFSET,
  FLOATING_OVERLAY_VIEWPORT_PADDING,
  getFloatingOverlayAnchorMetrics,
  getFloatingOverlayLeft,
  useFloatingOverlayLayout,
  type FloatingOverlayLayout,
} from "./use-floating-overlay-layout";

const HELP_MAX_WIDTH = 520;
const HELP_MIN_WIDTH = 220;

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

function getPreferredPlacement(
  anchor: HTMLElement,
  preferredPlacement: FormulaAutocompleteMenuPlacement | null,
  contentHeight: number,
): FormulaAutocompleteMenuPlacement {
  const { availableAbove, availableBelow } = getFloatingOverlayAnchorMetrics(anchor);

  if (preferredPlacement === "above" && availableAbove >= contentHeight + FLOATING_OVERLAY_OFFSET) {
    return "above";
  }
  if (preferredPlacement === "below" && availableBelow >= contentHeight + FLOATING_OVERLAY_OFFSET) {
    return "below";
  }

  return availableBelow >= contentHeight || availableBelow >= availableAbove
    ? "below"
    : "above";
}

function computeLayout(
  anchor: HTMLElement,
  placement: FormulaAutocompleteMenuPlacement,
  contentHeight: number,
): FloatingOverlayLayout {
  const rect = anchor.getBoundingClientRect();
  const width = Math.min(HELP_MAX_WIDTH, Math.max(
    HELP_MIN_WIDTH,
    window.innerWidth - (FLOATING_OVERLAY_VIEWPORT_PADDING * 2),
  ));
  const left = getFloatingOverlayLeft(rect, width);
  const top = placement === "above"
    ? Math.max(
        FLOATING_OVERLAY_VIEWPORT_PADDING,
        rect.top - contentHeight - FLOATING_OVERLAY_OFFSET,
      )
    : Math.min(
        window.innerHeight - contentHeight - FLOATING_OVERLAY_VIEWPORT_PADDING,
        rect.bottom + FLOATING_OVERLAY_OFFSET,
      );

  return { left, top, width };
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
  const computeSignatureHelpLayout = useCallback((anchor: HTMLElement) => {
    if (!help) return null;

    const contentHeight = getFormulaSignatureHelpContentHeight(help);
    const placement = getPreferredPlacement(anchor, preferredPlacement, contentHeight);
    return computeLayout(anchor, placement, contentHeight);
  }, [help, preferredPlacement]);
  const layout = useFloatingOverlayLayout({
    anchorRef,
    computeLayout: computeSignatureHelpLayout,
    enabled: visible && Boolean(help),
  });

  if (!visible || !help || !layout || typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      data-testid="formula-signature-help"
      role="note"
      aria-label="Function signature"
      className="fixed z-[55] max-w-[520px] rounded-md border border-gray-300 bg-white px-3 py-2 text-[12px] leading-5 text-gray-600 shadow-md"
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
