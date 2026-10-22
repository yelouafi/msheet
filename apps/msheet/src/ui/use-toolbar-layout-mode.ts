import {
  useCallback,
  useLayoutEffect,
  useRef,
  useState,
  type RefObject,
} from "react";

export type ToolbarLayoutMode = "full" | "compact" | "condensed";

const OVERFLOW_TOLERANCE = 1;

function getInitialLayoutMode(): ToolbarLayoutMode {
  if (typeof window === "undefined") return "full";

  // Real browsers start with the full layout so its intrinsic width can be
  // measured. The media-query fallback keeps non-layout test environments
  // deterministic when ResizeObserver is unavailable.
  if (typeof window.ResizeObserver === "function") return "full";
  if (typeof window.matchMedia === "function"
    && window.matchMedia("(max-width: 1100px)").matches) {
    return "compact";
  }
  return "full";
}

/**
 * `triggerRef` is the overflow trigger beside the content: it shows only while groups are collapsed, so returning to the
 * full layout also gains its width (and the row gap before it).
 */
export function useToolbarLayoutMode(
  contentRef: RefObject<HTMLDivElement | null>,
  contentVersion?: unknown,
  triggerRef?: RefObject<HTMLElement | null>,
): ToolbarLayoutMode {
  const [mode, setMode] = useState<ToolbarLayoutMode>(getInitialLayoutMode);
  const requiredWidthsRef = useRef<Partial<Record<ToolbarLayoutMode, number>>>({});

  const measure = useCallback(() => {
    const content = contentRef.current;
    if (!content) return;

    const availableWidth = content.clientWidth;
    if (availableWidth <= 0) return;

    const requiredWidth = content.scrollWidth;
    requiredWidthsRef.current[mode] = requiredWidth;

    if (requiredWidth > availableWidth + OVERFLOW_TOLERANCE) {
      if (mode === "full") setMode("compact");
      else if (mode === "compact") setMode("condensed");
      return;
    }

    const fullWidth = requiredWidthsRef.current.full;
    const compactWidth = requiredWidthsRef.current.compact;
    const trigger = triggerRef?.current, row = content.parentElement;
    const triggerRoom = trigger && trigger.offsetWidth > 0
      ? trigger.offsetWidth + (row ? parseFloat(getComputedStyle(row).columnGap) || 0 : 0) : 0;
    if (mode !== "full"
      && fullWidth !== undefined
      && fullWidth <= availableWidth + triggerRoom + OVERFLOW_TOLERANCE) {
      setMode("full");
    } else if (mode === "condensed"
      && compactWidth !== undefined
      && compactWidth <= availableWidth + OVERFLOW_TOLERANCE) {
      setMode("compact");
    }
  }, [contentRef, mode, triggerRef]);

  useLayoutEffect(() => {
    measure();
  }, [measure, contentVersion]);

  useLayoutEffect(() => {
    const content = contentRef.current;
    if (!content || typeof window.ResizeObserver !== "function") return undefined;

    const observer = new window.ResizeObserver(measure);
    observer.observe(content);
    return () => observer.disconnect();
  }, [contentRef, measure]);

  return mode;
}
