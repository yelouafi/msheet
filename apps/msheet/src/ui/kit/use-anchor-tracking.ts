import {useLayoutEffect, useRef, type RefObject} from "react";

export interface AnchorTrackingOptions {
  /** Default true; while false nothing is tracked. */
  enabled?: boolean;
  /** Also runs `update` when this element resizes (where ResizeObserver exists). */
  anchorRef?: RefObject<HTMLElement | null>;
  /** Scrolls inside this element (the floating surface's own lists) do not move the anchor, so they are ignored. */
  ignoreScrollInside?: RefObject<HTMLElement | null>;
}

/**
 * Re-measures a floating surface placed against an anchor (docs/ui-shell.md, "Reusable building blocks"): runs `update`
 * once when enabled, then on window resize, on any scroll (capture phase, so an ancestor's scroll counts) outside
 * `ignoreScrollInside`, and when the anchor resizes. The position itself comes from `kit/placement.ts`.
 */
export function useAnchorTracking(update: () => void, {enabled = true, anchorRef, ignoreScrollInside}: AnchorTrackingOptions = {}) {
  const latest = useRef(update);
  latest.current = update;
  useLayoutEffect(() => {
    if (!enabled) return undefined;
    const run = () => latest.current();
    const scroll = (event: Event) => {
      const inside = ignoreScrollInside?.current;
      if (inside && event.target instanceof Node && inside.contains(event.target)) return;
      run();
    };
    run();
    window.addEventListener("resize", run);
    window.addEventListener("scroll", scroll, true);
    const anchor = anchorRef?.current;
    const observer = anchor && typeof ResizeObserver !== "undefined" ? new ResizeObserver(run) : null;
    if (anchor) observer?.observe(anchor);
    return () => {
      window.removeEventListener("resize", run);
      window.removeEventListener("scroll", scroll, true);
      observer?.disconnect();
    };
  }, [enabled, anchorRef, ignoreScrollInside]);
}
