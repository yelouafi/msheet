import {createContext, useContext, useEffect, useId, useRef, useState, type ReactNode} from "react";
import {createPortal} from "react-dom";
import {handleToolbarKeyDown} from "./toolbar-keyboard";
import {useToolbarLayoutMode} from "./use-toolbar-layout-mode";

const FloatingContentHost = createContext<HTMLDivElement | null>(null);

/** Feedback and dialogs stay visible when their owning toolbar controls collapse. */
export function ToolbarFloatingContent({children}: {children: ReactNode}) {
  const host = useContext(FloatingContentHost);
  return host ? createPortal(children, host) : children;
}

/** App chrome only: keeps controls mounted and measures their available width. */
export function WorkbookToolbar({label, primaryLabel, moreLabel, primary, children, testId}: {
  label: string; primaryLabel: string; moreLabel: string; primary: ReactNode; children: ReactNode; testId: string;
}) {
  const content = useRef<HTMLDivElement>(null), overflow = useRef<HTMLDivElement>(null), trigger = useRef<HTMLButtonElement>(null);
  const mode = useToolbarLayoutMode(content, children), compact = mode !== "full";
  const [expanded, setExpanded] = useState(false), [floatingHost, setFloatingHost] = useState<HTMLDivElement | null>(null);
  const id = useId();
  useEffect(() => {
    // A resize must not hide the focused control.
    if (compact && overflow.current?.contains(document.activeElement)) setExpanded(true);
  }, [compact]);
  return <FloatingContentHost.Provider value={floatingHost}>
    <div role="toolbar" aria-label={label} data-testid={testId} data-layout-mode={mode}
      className="shrink-0 border-b border-gray-200 bg-white px-2 py-1" onKeyDown={event => {
        if (event.key === "Escape" && expanded && event.target instanceof Element
          && !event.target.closest('input, textarea, select, [contenteditable="true"], [role="menu"], [role="dialog"], details[open]')) {
          event.preventDefault(); event.stopPropagation(); setExpanded(false); trigger.current?.focus(); return;
        }
        handleToolbarKeyDown(event);
      }}>
      <div ref={content} data-testid={`${testId}-content`} className={`flex min-w-0 items-center gap-1 ${compact && expanded ? "flex-wrap" : ""}`}>
        <div role="group" aria-label={primaryLabel} className={`flex shrink-0 items-center gap-1 ${mode === "condensed" ? "[&_[data-toolbar-label]]:hidden" : ""}`}>
          {primary}
        </div>
        <button ref={trigger} type="button" hidden={!compact} aria-label={moreLabel} aria-expanded={expanded} aria-controls={id}
          className="shrink-0 whitespace-nowrap rounded px-2 py-1 text-sm hover:bg-gray-100"
          onClick={() => setExpanded(value => !value)}>{mode === "condensed" ? "⋯" : moreLabel}</button>
        <div ref={overflow} id={id} hidden={compact && !expanded} role="group" aria-label={moreLabel} style={compact && !expanded ? {display: "none"} : undefined}
          className={compact ? "flex basis-full flex-wrap items-center gap-1 pt-1" : "flex shrink-0 items-center gap-1 whitespace-nowrap [&>*]:shrink-0"}>
          {children}
        </div>
      </div>
    </div>
    <div ref={setFloatingHost} />
  </FloatingContentHost.Provider>;
}
