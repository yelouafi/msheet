import {createContext, useCallback, useContext, useEffect, useId, useLayoutEffect, useRef, useState, type ReactNode} from "react";
import {createPortal} from "react-dom";
import {handleToolbarKeyDown} from "./toolbar-keyboard";
import {POPUP_SURFACE_SELECTOR} from "./kit/Popover";
import {useToolbarCollapse, type ToolbarCollapsibleGroup, type ToolbarGroupPriority} from "./use-toolbar-layout-mode";
import {MoreIcon} from "./icons";
import {ToolButton, ToolbarOverflowGroup} from "./toolbar-primitives";

const FloatingContentHost = createContext<HTMLDivElement | null>(null);
const ToolbarLayout = createContext<{
  collapsed: ReadonlySet<string>; overflow: HTMLDivElement | null;
  register(id: string, group: ToolbarCollapsibleGroup): () => void;
}>({collapsed: new Set(), overflow: null, register: () => () => {}});

/** Feedback and dialogs stay visible when their owning toolbar controls collapse. */
export function ToolbarFloatingContent({children}: {children: ReactNode}) {
  const host = useContext(FloatingContentHost);
  return host ? createPortal(children, host) : children;
}

/**
 * Presentation only: a toolbar group that moves into the overflow ("More tools") when the toolbar is too narrow for it,
 * keeping its place in the order. The overflow holds nothing else (docs/ui-shell.md, "Toolbar").
 */
export function ToolbarAdaptiveGroup({children, priority = "full", label, continues = false}: {
  children: ReactNode; priority?: ToolbarGroupPriority; label?: string;
  /**
   * In the overflow, the group stays on the previous group's line (the same toolbar section) when that group is there
   * too, instead of starting a section.
   */
  continues?: boolean;
}) {
  const {collapsed: collapsedIds, overflow, register} = useContext(ToolbarLayout);
  const id = useId(), collapsed = collapsedIds.has(id);
  // The group's place in the toolbar: its overflow slot is kept in the same document order as these markers, so groups
  // that collapse at different widths still appear in toolbar order (portals alone append in collapse order).
  const marker = useRef<HTMLSpanElement>(null), inline = useRef<HTMLDivElement>(null), [slot, setSlot] = useState<HTMLDivElement | null>(null);
  useLayoutEffect(() => register(id, {priority, element: () => inline.current, marker: () => marker.current}), [register, id, priority]);
  useLayoutEffect(() => {
    const place = marker.current;
    if (!overflow || !place) return;
    const element = document.createElement("div");
    element.className = "contents";
    element.setAttribute("data-overflow-continues", String(continues));
    overflowSlotMarkers.set(element, place);
    const next = Array.from(overflow.children).find(child => {
      const other = overflowSlotMarkers.get(child);
      return other !== undefined && (place.compareDocumentPosition(other) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0;
    });
    overflow.insertBefore(element, next ?? null);
    setSlot(element);
    return () => {element.remove(); setSlot(null);};
  }, [overflow, continues]);
  const group = <div ref={inline} data-toolbar-group="" role={label ? "group" : undefined} aria-label={label} className="flex shrink-0 items-center gap-1">{children}</div>;
  // In the overflow each toolbar section starts a line under a divider (hidden above the first section,
  // `syncOverflowDividers`); the row's own separators are left out there (`ToolbarOverflowGroup`).
  const overflowGroup = <ToolbarOverflowGroup.Provider value={true}>
    <div aria-hidden="true" data-overflow-divider={continues ? "continues" : ""} className="h-px basis-full bg-border" />
    <div data-toolbar-group="" role={label ? "group" : undefined} aria-label={label} className="flex items-center gap-1">{children}</div>
  </ToolbarOverflowGroup.Provider>;
  // A collapsed group never renders inline, even before its slot exists: the toolbar measures its width in that commit.
  return <>{collapsed ? slot ? createPortal(overflowGroup, slot) : null : group}<span ref={marker} hidden /></>;
}
const overflowSlotMarkers = new WeakMap<Element, Element>();

/**
 * Shows an overflow group's divider (a new section line) only when another group precedes it in the overflow, and for a
 * `continues` group only when the group it continues is not there (slots of inline groups are empty). An inline
 * `continues` group does not end its section: the font size steps share a line while the size box between them is inline.
 */
export function syncOverflowDividers(overflow: Element) {
  let seen = false, previousFilled = false;
  for (const slot of Array.from(overflow.children)) {
    const divider = slot.querySelector<HTMLElement>(":scope > [data-overflow-divider]");
    const continues = slot.getAttribute("data-overflow-continues") === "true";
    const filled = slot.childElementCount > 0;
    if (divider) {const hidden = !seen || (continues && previousFilled); if (divider.hidden !== hidden) divider.hidden = hidden;}
    if (filled) {previousFilled = true; seen = true;} else if (!continues) previousFilled = false;
  }
}

/** App chrome only; commands and availability remain owned by session. */
export function WorkbookToolbar({label, moreLabel, primary, testId, trailing, aliasTestId}: {
  label: string; moreLabel: string; primary: ReactNode; testId: string; trailing?: ReactNode; aliasTestId?: string;
}) {
  const content = useRef<HTMLDivElement>(null), root = useRef<HTMLDivElement>(null), trigger = useRef<HTMLButtonElement>(null);
  const [groups, setGroups] = useState<ReadonlyMap<string, ToolbarCollapsibleGroup>>(() => new Map());
  const register = useCallback((groupId: string, group: ToolbarCollapsibleGroup) => {
    setGroups(current => new Map(current).set(groupId, group));
    return () => setGroups(current => {const next = new Map(current); next.delete(groupId); return next;});
  }, []);
  const {collapsed: collapsedIds, mode} = useToolbarCollapse(content, groups, primary, trigger);
  const [expanded, setExpanded] = useState(false), [floatingHost, setFloatingHost] = useState<HTMLDivElement | null>(null);
  const [overflowHost, setOverflowHost] = useState<HTMLDivElement | null>(null);
  const id = useId(), collapsed = mode !== "full";
  // Every group fits: the overflow has nothing to show, so its trigger is hidden and the panel closes.
  if (!collapsed && expanded) setExpanded(false);
  // Collapsing changes the overflow in this toolbar's commit; groups that mount later portal in their own commits, which
  // the observer follows.
  useLayoutEffect(() => {if (overflowHost) syncOverflowDividers(overflowHost);});
  useLayoutEffect(() => {
    if (!overflowHost) return undefined;
    syncOverflowDividers(overflowHost);
    const observer = new MutationObserver(() => syncOverflowDividers(overflowHost));
    observer.observe(overflowHost, {childList: true, subtree: true});
    return () => observer.disconnect();
  }, [overflowHost]);
  useEffect(() => {
    if (!expanded) return;
    const dismiss = (event: PointerEvent) => {
      if (event.target instanceof Element && (root.current?.contains(event.target) || event.target.closest(POPUP_SURFACE_SELECTOR))) return;
      setExpanded(false);
    };
    document.addEventListener("pointerdown", dismiss);
    return () => document.removeEventListener("pointerdown", dismiss);
  }, [expanded]);
  return <FloatingContentHost.Provider value={floatingHost}><ToolbarLayout.Provider value={{collapsed: collapsedIds, overflow: overflowHost, register}}>
    <div ref={root} role="toolbar" aria-label={label} data-testid={testId} data-layout-mode={mode}
      className="relative z-(--layer-chrome) shrink-0 border-b border-border-strong bg-surface-muted text-fg-secondary" onKeyDown={event => {
        // Escape closes the overflow unless a popup inside it (a kit Popover or Menu, a non-kit menu) owns the key.
        if (event.key === "Escape" && expanded && !event.defaultPrevented && event.target instanceof Element
          && !event.target.closest(POPUP_SURFACE_SELECTOR)) {
          event.preventDefault(); event.stopPropagation(); setExpanded(false); trigger.current?.focus(); return;
        }
        handleToolbarKeyDown(event);
      }}>
      <div data-testid={aliasTestId} data-layout-mode={mode} className="contents">
      <div className="flex h-[34px] min-w-0 items-center gap-1 px-2">
        <div ref={content} data-testid={`${testId}-content`} className="flex min-w-0 flex-1 items-center gap-1">
          <div className="flex shrink-0 items-center gap-1">{primary}</div>
        </div>
        <ToolButton testId={`${testId}-more`} buttonRef={trigger} title={moreLabel} ariaExpanded={expanded} ariaControls={id} className="shrink-0"
          hidden={!collapsed} onClick={() => setExpanded(value => !value)}><MoreIcon /></ToolButton>
        {trailing}
      </div>
      <div id={id} hidden={!expanded} role="group" aria-label={moreLabel} data-testid={`${testId}-overflow`}
        className="absolute right-2 top-full z-(--layer-popover) mt-1 w-[min(720px,calc(100vw-16px))] max-h-[calc(100dvh-140px)] overflow-auto overscroll-contain rounded-popover border border-border bg-surface p-3 shadow-popover">
        <div ref={setOverflowHost} className="flex flex-wrap items-center gap-2" />
      </div>
      </div>
    </div>
    <div ref={setFloatingHost} />
  </ToolbarLayout.Provider></FloatingContentHost.Provider>;
}
