import {
  useLayoutEffect,
  useState,
  type RefObject,
} from "react";

export type FloatingOverlayPlacement = "above" | "below";

export interface FloatingOverlayLayout {
  left: number;
  top: number;
  width: number;
  maxHeight?: number;
}

interface FloatingOverlayAnchorMetrics {
  availableAbove: number;
  availableBelow: number;
  rect: DOMRect;
}

interface UseFloatingOverlayLayoutOptions<
  TAnchor extends HTMLElement,
  TLayout extends FloatingOverlayLayout,
> {
  anchorRef: RefObject<TAnchor | null>;
  computeLayout: (anchor: TAnchor) => TLayout | null;
  enabled: boolean;
  onHidden?: () => void;
}

export const FLOATING_OVERLAY_OFFSET = 4;
export const FLOATING_OVERLAY_VIEWPORT_PADDING = 8;

export function getFloatingOverlayAnchorMetrics(
  anchor: HTMLElement,
  viewportPadding: number = FLOATING_OVERLAY_VIEWPORT_PADDING,
): FloatingOverlayAnchorMetrics {
  const rect = anchor.getBoundingClientRect();

  return {
    availableAbove: Math.max(0, rect.top - viewportPadding),
    availableBelow: Math.max(0, window.innerHeight - rect.bottom - viewportPadding),
    rect,
  };
}

export function getFloatingOverlayLeft(
  rect: DOMRect,
  width: number,
  viewportPadding: number = FLOATING_OVERLAY_VIEWPORT_PADDING,
): number {
  return Math.min(
    window.innerWidth - width - viewportPadding,
    Math.max(viewportPadding, rect.left),
  );
}

export function useFloatingOverlayLayout<
  TAnchor extends HTMLElement = HTMLElement,
  TLayout extends FloatingOverlayLayout = FloatingOverlayLayout,
>({
  anchorRef,
  computeLayout,
  enabled,
  onHidden,
}: UseFloatingOverlayLayoutOptions<TAnchor, TLayout>): TLayout | null {
  const [layout, setLayout] = useState<TLayout | null>(null);

  useLayoutEffect(() => {
    if (!enabled || typeof window === "undefined") {
      setLayout(null);
      onHidden?.();
      return;
    }

    const updateLayout = () => {
      const anchor = anchorRef.current;
      setLayout(anchor ? computeLayout(anchor) : null);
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
  }, [anchorRef, computeLayout, enabled, onHidden]);

  return layout;
}
