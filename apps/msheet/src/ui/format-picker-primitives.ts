import {
  useCallback,
  useEffect,
  type Dispatch,
  type RefObject,
  type SetStateAction,
} from "react";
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
  useEffect(() => {
    if (!open) return undefined;

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      buttonRef.current?.focus();
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [buttonRef, open, rootRef, setOpen]);
}
