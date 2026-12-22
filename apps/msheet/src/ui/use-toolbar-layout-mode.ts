import {useCallback, useLayoutEffect, useRef, useState, type RefObject} from "react";

export type ToolbarLayoutMode = "full" | "compact" | "condensed";

/**
 * A collapsible toolbar group: `optional` groups move to the overflow first, then `full` ones, then `compact` ones, each
 * rightmost first. `essential` groups go last, only once every other group is in the overflow and the row still does not
 * fit (narrow windows).
 */
export type ToolbarGroupPriority = "optional" | "full" | "compact" | "essential";
const PRIORITY_ORDER: Readonly<Record<ToolbarGroupPriority, number>> = {optional: 0, full: 1, compact: 2, essential: 3};
export interface ToolbarCollapsibleGroup {
  readonly priority: ToolbarGroupPriority;
  /** The group's inline element while it is in the toolbar row, else null. */
  readonly element: () => HTMLElement | null;
  /** A node at the group's place in the toolbar (ordering only). */
  readonly marker: () => Element | null;
}

const OVERFLOW_TOLERANCE = 1;
/** Room assumed for the overflow trigger before it was ever shown (a ToolButton plus the row gap). */
const DEFAULT_TRIGGER_ROOM = 32;

/**
 * Which groups collapse into the overflow, from the measured free width: groups leave the row one at a time (by
 * priority, `optional` first and `essential` last, each rightmost first) only until the rest fits beside the overflow trigger. Each
 * group's width is remembered from when it was last inline, so widening the toolbar brings groups back as soon as
 * they fit again.
 */
export function useToolbarCollapse(
  contentRef: RefObject<HTMLDivElement | null>,
  groups: ReadonlyMap<string, ToolbarCollapsibleGroup>,
  contentVersion: unknown,
  triggerRef: RefObject<HTMLElement | null>,
): {collapsed: ReadonlySet<string>; mode: ToolbarLayoutMode} {
  const [collapsed, setCollapsed] = useState<ReadonlySet<string>>(() => new Set());
  const widths = useRef(new Map<string, number>()), triggerRoom = useRef(DEFAULT_TRIGGER_ROOM);
  const latest = useRef(collapsed); latest.current = collapsed;

  const measure = useCallback(() => {
    const content = contentRef.current;
    if (!content) return;
    const visibleWidth = content.clientWidth;
    if (visibleWidth <= 0) return;
    const gap = parseFloat(getComputedStyle(content).columnGap) || 0;
    const current = latest.current;
    let inlineWidth = 0;
    for (const [id, group] of groups) {
      const element = current.has(id) ? null : group.element();
      if (!element) continue;
      const width = element.getBoundingClientRect().width + gap;
      widths.current.set(id, width); inlineWidth += width;
    }
    const trigger = triggerRef.current;
    if (trigger && trigger.offsetWidth > 0) {
      const row = content.parentElement;
      triggerRoom.current = trigger.offsetWidth + (row ? parseFloat(getComputedStyle(row).columnGap) || 0 : 0);
    }
    // The row without any collapsible group, and the width available with the trigger hidden. The row's own width is
    // its children's: `scrollWidth` also counts the unused room of the flexible content box, which would read as fixed
    // content and keep groups collapsed after widening.
    const children = Array.from(content.children);
    const intrinsic = children.reduce((sum, child) => sum + child.getBoundingClientRect().width, 0) + gap * Math.max(0, children.length - 1);
    const fixed = intrinsic - inlineWidth;
    const available = visibleWidth + (current.size > 0 ? triggerRoom.current : 0);
    const order = [...groups].sort(([, a], [, b]) => {
      if (a.priority !== b.priority) return PRIORITY_ORDER[a.priority] - PRIORITY_ORDER[b.priority];
      const am = a.marker(), bm = b.marker();
      return am && bm ? (am.compareDocumentPosition(bm) & Node.DOCUMENT_POSITION_FOLLOWING ? 1 : -1) : 0;
    });
    let total = fixed + order.reduce((sum, [id]) => sum + (widths.current.get(id) ?? 0), 0);
    const next = new Set<string>();
    for (const [id] of order) {
      if (total <= available - (next.size > 0 ? triggerRoom.current : 0) + OVERFLOW_TOLERANCE) break;
      next.add(id); total -= widths.current.get(id) ?? 0;
    }
    if (next.size !== current.size || [...next].some(id => !current.has(id))) setCollapsed(next);
  }, [contentRef, groups, triggerRef]);

  useLayoutEffect(() => {measure();}, [measure, contentVersion, collapsed]);

  useLayoutEffect(() => {
    const content = contentRef.current;
    if (!content || typeof window.ResizeObserver !== "function") return undefined;
    const observer = new window.ResizeObserver(measure);
    observer.observe(content);
    return () => observer.disconnect();
  }, [contentRef, measure]);

  const mode: ToolbarLayoutMode = collapsed.size === 0 ? "full" : collapsed.size >= groups.size ? "condensed" : "compact";
  return {collapsed, mode};
}
