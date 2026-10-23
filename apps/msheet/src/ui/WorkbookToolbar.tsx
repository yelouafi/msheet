import {createContext, useContext, useEffect, useId, useLayoutEffect, useRef, useState, type ReactNode} from "react";
import {createPortal} from "react-dom";
import {handleToolbarKeyDown} from "./toolbar-keyboard";
import {POPUP_SURFACE_SELECTOR} from "./kit/Popover";
import {useToolbarLayoutMode, type ToolbarLayoutMode} from "./use-toolbar-layout-mode";
import {MoreIcon} from "./icons";
import {ToolButton} from "./toolbar-primitives";

const FloatingContentHost = createContext<HTMLDivElement | null>(null);
const ToolbarLayout = createContext<{mode: ToolbarLayoutMode; overflow: HTMLDivElement | null}>({mode: "full", overflow: null});

/** Feedback and dialogs stay visible when their owning toolbar controls collapse. */
export function ToolbarFloatingContent({children}: {children: ReactNode}) {
  const host = useContext(FloatingContentHost);
  return host ? createPortal(children, host) : children;
}

/**
 * Presentation only: a toolbar group that moves into the overflow ("More tools") when the toolbar is too narrow for it,
 * keeping its place in the order. The overflow holds nothing else (docs/ui-shell.md, "Toolbar").
 */
export function ToolbarAdaptiveGroup({children, priority = "full", label}: {children: ReactNode; priority?: "full" | "compact"; label?: string}) {
  const {mode, overflow} = useContext(ToolbarLayout);
  const collapsed = priority === "full" ? mode !== "full" : mode === "condensed";
  // The group's place in the toolbar: its overflow slot is kept in the same document order as these markers, so groups
  // that collapse at different widths still appear in toolbar order (portals alone append in collapse order).
  const marker = useRef<HTMLSpanElement>(null), [slot, setSlot] = useState<HTMLDivElement | null>(null);
  useLayoutEffect(() => {
    const place = marker.current;
    if (!overflow || !place) return;
    const element = document.createElement("div");
    element.className = "contents";
    overflowSlotMarkers.set(element, place);
    const next = Array.from(overflow.children).find(child => {
      const other = overflowSlotMarkers.get(child);
      return other !== undefined && (place.compareDocumentPosition(other) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0;
    });
    overflow.insertBefore(element, next ?? null);
    setSlot(element);
    return () => {element.remove(); setSlot(null);};
  }, [overflow]);
  const group = <div data-toolbar-group="" role={label ? "group" : undefined} aria-label={label} className="flex items-center gap-1">{children}</div>;
  // A collapsed group never renders inline, even before its slot exists: the toolbar measures its width in that commit.
  return <>{collapsed ? slot ? createPortal(group, slot) : null : group}<span ref={marker} hidden /></>;
}
const overflowSlotMarkers = new WeakMap<Element, Element>();

/** App chrome only; commands and availability remain owned by session. */
export function WorkbookToolbar({label, moreLabel, primary, testId, trailing, aliasTestId}: {
  label: string; moreLabel: string; primary: ReactNode; testId: string; trailing?: ReactNode; aliasTestId?: string;
}) {
  const content = useRef<HTMLDivElement>(null), root = useRef<HTMLDivElement>(null), trigger = useRef<HTMLButtonElement>(null);
  const mode = useToolbarLayoutMode(content, primary, trigger);
  const [expanded, setExpanded] = useState(false), [floatingHost, setFloatingHost] = useState<HTMLDivElement | null>(null);
  const [overflowHost, setOverflowHost] = useState<HTMLDivElement | null>(null);
  const id = useId(), collapsed = mode !== "full";
  // Every group fits: the overflow has nothing to show, so its trigger is hidden and the panel closes.
  if (!collapsed && expanded) setExpanded(false);
  useEffect(() => {
    if (!expanded) return;
    const dismiss = (event: PointerEvent) => {
      if (event.target instanceof Element && (root.current?.contains(event.target) || event.target.closest(POPUP_SURFACE_SELECTOR))) return;
      setExpanded(false);
    };
    document.addEventListener("pointerdown", dismiss);
    return () => document.removeEventListener("pointerdown", dismiss);
  }, [expanded]);
  return <FloatingContentHost.Provider value={floatingHost}><ToolbarLayout.Provider value={{mode, overflow: overflowHost}}>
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
