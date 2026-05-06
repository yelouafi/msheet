import {
  useCallback,
  type Dispatch,
  type RefObject,
  type SetStateAction,
} from "react";
import { useDismissibleLayer } from "./use-dismissible-layer";
import {
  getFloatingOverlayLeft,
  useFloatingOverlayLayout,
} from "./use-floating-overlay-layout";

export interface FixedDropdownPosition {
  top: number;
  left: number;
  width: number;
  maxHeight: number;
}

type FixedDropdownWidth = number | "anchor";
type OpenAboveStrategy = "more-space" | "when-below-cramped";

export function getFixedDropdownPosition(
  anchor: HTMLElement,
  {
    width,
    maxHeight,
    minHeight,
    gap = 4,
    viewportPadding = 8,
    openAboveStrategy = "more-space",
    minimumComfortableHeight = minHeight,
  }: {
    width: FixedDropdownWidth;
    maxHeight: number;
    minHeight: number;
    gap?: number;
    viewportPadding?: number;
    openAboveStrategy?: OpenAboveStrategy;
    minimumComfortableHeight?: number;
  },
): FixedDropdownPosition {
  const rect = anchor.getBoundingClientRect();
  const menuWidth = width === "anchor" ? rect.width : width;
  const spaceBelow = window.innerHeight - rect.bottom - gap - viewportPadding;
  const spaceAbove = rect.top - gap - viewportPadding;
  const openAbove = openAboveStrategy === "when-below-cramped"
    ? spaceBelow < minimumComfortableHeight && spaceAbove > spaceBelow
    : spaceAbove > spaceBelow;
  const availableHeight = openAbove ? spaceAbove : spaceBelow;
  const resolvedMaxHeight = Math.min(maxHeight, Math.max(minHeight, availableHeight));
  const left = getFloatingOverlayLeft(rect, menuWidth, viewportPadding);

  return {
    top: openAbove
      ? Math.max(viewportPadding, rect.top - gap - resolvedMaxHeight)
      : rect.bottom + gap,
    left,
    width: menuWidth,
    maxHeight: resolvedMaxHeight,
  };
}

export function useFixedDropdownPosition<T extends HTMLElement>({
  open,
  anchorRef,
  width,
  maxHeight,
  minHeight,
  openAboveStrategy,
  minimumComfortableHeight,
  recalculationKey,
}: {
  open: boolean;
  anchorRef: RefObject<T | null>;
  width: FixedDropdownWidth;
  maxHeight: number;
  minHeight: number;
  openAboveStrategy?: OpenAboveStrategy;
  minimumComfortableHeight?: number;
  recalculationKey?: unknown;
}): FixedDropdownPosition | null {
  const computePosition = useCallback((anchor: HTMLElement) => (
    getFixedDropdownPosition(anchor, {
      width,
      maxHeight,
      minHeight,
      openAboveStrategy,
      minimumComfortableHeight,
    })
  ), [
    maxHeight,
    minHeight,
    minimumComfortableHeight,
    openAboveStrategy,
    recalculationKey,
    width,
  ]);

  return useFloatingOverlayLayout({
    anchorRef,
    computeLayout: computePosition,
    enabled: open,
  });
}

export function useFixedDropdownDismissal<
  TRoot extends HTMLElement,
  TButton extends HTMLElement,
>(
  open: boolean,
  rootRef: RefObject<TRoot | null>,
  buttonRef: RefObject<TButton | null>,
  setOpen: Dispatch<SetStateAction<boolean>>,
) {
  useDismissibleLayer({
    open,
    pointerEventName: "mousedown",
    restoreFocusRef: buttonRef,
    rootRef,
    setOpen,
  });
}
