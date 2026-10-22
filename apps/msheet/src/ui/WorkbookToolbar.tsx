import {createContext, useContext, useEffect, useId, useRef, useState, type ReactNode} from "react";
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

/** Advanced controls share the toolbar overflow without duplicating command owners. */
export function ToolbarOverflowContent({children}: {children: ReactNode}) {
  const {overflow} = useContext(ToolbarLayout);
  return overflow ? createPortal(children, overflow) : children;
}

/** Presentation only: less frequent controls move into the same overflow panel. */
export function ToolbarAdaptiveGroup({children, priority = "full", label}: {children: ReactNode; priority?: "full" | "compact"; label?: string}) {
  const {mode, overflow} = useContext(ToolbarLayout);
  const collapsed = priority === "full" ? mode !== "full" : mode === "condensed";
  const group = <div role={label ? "group" : undefined} aria-label={label} className="flex items-center gap-1">{children}</div>;
  return collapsed && overflow ? createPortal(group, overflow) : group;
}

/** App chrome only; commands and availability remain owned by session. */
export function WorkbookToolbar({label, moreLabel, primary, children, testId, trailing, aliasTestId}: {
  label: string; moreLabel: string; primary: ReactNode; children: ReactNode; testId: string; trailing?: ReactNode; aliasTestId?: string;
}) {
  const content = useRef<HTMLDivElement>(null), root = useRef<HTMLDivElement>(null), trigger = useRef<HTMLButtonElement>(null);
  const mode = useToolbarLayoutMode(content, primary);
  const [expanded, setExpanded] = useState(false), [floatingHost, setFloatingHost] = useState<HTMLDivElement | null>(null);
  const [overflowHost, setOverflowHost] = useState<HTMLDivElement | null>(null);
  const id = useId();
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
      className="relative z-30 shrink-0 border-b border-gray-300 bg-gray-50 text-gray-700" onKeyDown={event => {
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
          onClick={() => setExpanded(value => !value)}><MoreIcon /></ToolButton>
        {trailing}
      </div>
      <div id={id} hidden={!expanded} role="group" aria-label={moreLabel} data-testid={`${testId}-overflow`}
        className="absolute right-2 top-full z-50 mt-1 w-[min(720px,calc(100vw-16px))] max-h-[calc(100dvh-140px)] overflow-auto overscroll-contain rounded-lg border border-gray-200 bg-white p-3 shadow-[0_12px_36px_rgba(15,23,42,0.18)]">
        <div ref={setOverflowHost} className="flex flex-wrap items-center gap-2 empty:hidden [&:not(:empty)]:mb-2 [&:not(:empty)]:border-b [&:not(:empty)]:border-gray-100 [&:not(:empty)]:pb-2" />
        <div className="flex flex-wrap items-center gap-2">{children}</div>
      </div>
      </div>
    </div>
    <div ref={setFloatingHost} />
  </ToolbarLayout.Provider></FloatingContentHost.Provider>;
}
