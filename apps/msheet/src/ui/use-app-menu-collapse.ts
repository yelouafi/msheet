import {useLayoutEffect, useRef, useState, type RefObject} from "react";
import {APP_MENU_CATEGORIES} from "./app-menu-schema";

const NAME_MIN = 96;
const SAVE_MIN = 80;
// The overflow uses a fixed w-8 ToolButton, including its padding.
const MORE_WIDTH = 32;

/** The longest prefix that fits, reserving room for More only when some categories are hidden. */
export function fitAppMenuCategories(widths: readonly number[], moreWidth: number, available: number): number {
  let width = widths.reduce((sum, trigger) => sum + trigger, 0);
  if (width <= available) return widths.length;
  for (let count = widths.length - 1; count > 0; count--) {
    width -= widths[count]!;
    if (width + moreWidth <= available) return count;
  }
  return 0;
}

export function appMenuTrigger(bar: HTMLElement | null, category: string) {
  return bar?.querySelector<HTMLButtonElement>(`button[aria-controls="app-menu-${category}"]`);
}

/** Measure intrinsic trigger widths once per label set, independently of the space filled by the name and spacer. */
export function useAppMenuCollapse(barRef: RefObject<HTMLDivElement | null>, labelKey: string, open: boolean) {
  const total = APP_MENU_CATEGORIES.length;
  const [count, setCount] = useState(total);
  const naturalWidths = useRef<{labelKey: string; widths: number[]}>(undefined);
  const focusMore = useRef(false);
  const frozen = useRef(false);

  const freeze = () => {
    // The event came from this rendered prefix. Supersede any fit queued by a resize before the click commits.
    frozen.current = true;
    focusMore.current = false;
    setCount(count);
  };

  const measure = () => {
    const bar = barRef.current, row = bar?.parentElement;
    if (!row?.hasAttribute("data-identity-line")) return;
    const rowWidth = row.clientWidth;
    if (rowWidth === 0) {
      if (!frozen.current) setCount(total);
      return;
    }

    if (naturalWidths.current?.labelKey !== labelKey && !frozen.current) {
      if (count !== total) {setCount(total); return;}
      naturalWidths.current = {labelKey, widths: APP_MENU_CATEGORIES.map(category =>
        appMenuTrigger(bar, category)!.getBoundingClientRect().width)};
    }
    const widths = naturalWidths.current?.widths;
    if (!widths || widths.some(width => width === 0)) {
      naturalWidths.current = undefined;
      return;
    }
    const gap = parseFloat(getComputedStyle(row).columnGap) || 0;
    let required = gap * (row.children.length - 1);
    for (const child of Array.from(row.children)) {
      if (child === bar || child.hasAttribute("data-identity-spacer")) continue;
      const name = child.querySelector<HTMLElement>('[data-testid="workbook-name"]');
      const save = child.querySelector<HTMLElement>('[data-testid="workbook-save-state"]');
      required += name ? Math.min(name.scrollWidth, NAME_MIN)
        : save ? Math.min(save.scrollWidth, SAVE_MIN) : child.getBoundingClientRect().width;
    }
    const available = rowWidth - required;
    const next = frozen.current ? count : fitAppMenuCategories(widths, MORE_WIDTH, available);
    const used = widths.slice(0, next).reduce((sum, width) => sum + width, next < total ? MORE_WIDTH : 0);
    row.toggleAttribute("data-menu-tight", available < used);
    row.toggleAttribute("data-menu-at-minimum", available <= used + 1);
    if (next === count) return;
    if (APP_MENU_CATEGORIES.slice(next).some(category => appMenuTrigger(bar, category) === document.activeElement)) {
      focusMore.current = true;
    }
    setCount(next);
  };

  useLayoutEffect(() => {
    frozen.current = open;
    measure();
    if (focusMore.current && count < total) {
      focusMore.current = false;
      appMenuTrigger(barRef.current, "more")?.focus();
    }
  });
  const latestMeasure = useRef(measure);
  latestMeasure.current = measure;
  useLayoutEffect(() => {
    const row = barRef.current?.parentElement;
    if (!row?.hasAttribute("data-identity-line") || typeof ResizeObserver !== "function") return;
    const observer = new ResizeObserver(() => latestMeasure.current());
    observer.observe(row);
    return () => observer.disconnect();
  }, [barRef]);

  return {visibleCount: count, freeze};
}
