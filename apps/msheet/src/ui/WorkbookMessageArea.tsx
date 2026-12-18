import {createContext, useEffect, useReducer, useRef, useState, type ReactNode} from "react";
import {nextMessageAreaEntry, selectMessageAreaEntry, type MessageAreaTier} from "./message-area";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";

export interface MessageAreaItem {
  /** Stable while the same notice is shown; a new notice from the same source gets a new id. */
  readonly id: string;
  readonly tier: MessageAreaTier;
  render(): ReactNode;
}

/** What a banner inside the area adds: the queue control (last on the right) and the focus return after a dismissal. */
export interface MessageAreaSlot {
  readonly queueControl: ReactNode;
  afterDismiss(): void;
}
export const MessageAreaSlotContext = createContext<MessageAreaSlot | null>(null);

/**
 * The one message area under the formula bar: shows the highest-priority notice (or the one the user cycled to with
 * "+N more") and collapses when empty. Information notices time out, paused while the area is hovered or focused.
 */
export function WorkbookMessageArea({items, displayLanguage, returnFocus, onVisibleChange}: {
  items: readonly MessageAreaItem[]; displayLanguage?: DisplayLanguageSetting;
  /** Called after a banner is dismissed (the dismiss button unmounts with it): the workspace returns focus to the grid. */
  returnFocus?: () => void;
  /** Called with the id of the notice shown (null when the area collapses) whenever it changes. */
  onVisibleChange?: (id: string | null) => void;
}) {
  const {t} = getUiStrings(displayLanguage);
  // When each notice was first shown: orders a tier by recency and starts an information notice's timeout.
  const firstSeen = useRef(new Map<string, number>()), [, refresh] = useReducer((count: number) => count + 1, 0);
  const [currentId, setCurrentId] = useState<string | null>(null);
  // Hover or focus pauses the information timeouts: the clock stands still at `pausedAt`, and resuming shifts every
  // first-seen time by the pause.
  const pausedAt = useRef<number | null>(null), hovered = useRef(false), focused = useRef(false);
  const seen = firstSeen.current, now = pausedAt.current ?? Date.now();
  for (const id of seen.keys()) if (!items.some(item => item.id === id)) seen.delete(id);
  const entries = items.map(item => {
    let postedAt = seen.get(item.id);
    if (postedAt === undefined) {postedAt = now; seen.set(item.id, postedAt);}
    return {...item, postedAt};
  });
  const {visible, queued, nextExpiry} = selectMessageAreaEntry(entries, now, currentId);
  const visibleId = visible?.id ?? null;
  useEffect(() => {onVisibleChange?.(visibleId);}, [visibleId, onVisibleChange]);
  // Whether focus was last inside the area and has not moved anywhere else since (a browser may report a blur with no
  // new target when the focused button is removed).
  const focusInside = useRef(false);
  // A notice that goes away by itself (its source cleared it) takes its focused button along, and an area that
  // collapses under the pointer gets no mouseleave: return focus to the grid so typing edits again, and end the pause
  // so later information notices still time out. A dismissal has already done both (`afterDismiss`).
  useEffect(() => {
    const active = document.activeElement, focusLost = focusInside.current && (!active || active === document.body);
    const hoverLost = hovered.current && visibleId === null;
    if (!focusLost && !hoverLost) return;
    if (focusLost) focused.current = focusInside.current = false;
    if (hoverLost) hovered.current = false;
    setPaused();
    if (focusLost) returnFocus?.();
  }, [visibleId]);
  useEffect(() => {
    if (nextExpiry === null || pausedAt.current !== null) return;
    const timer = setTimeout(refresh, Math.max(0, nextExpiry - Date.now()));
    return () => clearTimeout(timer);
  });
  const setPaused = () => {
    const paused = hovered.current || focused.current;
    if (paused && pausedAt.current === null) pausedAt.current = Date.now();
    else if (!paused && pausedAt.current !== null) {
      const pause = Date.now() - pausedAt.current; pausedAt.current = null;
      for (const [id, at] of seen) seen.set(id, at + pause);
    }
    refresh();
  };
  if (!visible) return null;
  const queueLabel = t("messageArea.showNext", {count: queued});
  const queueControl = queued ? <button type="button" data-testid="workbook-message-area-queued" aria-label={queueLabel} title={queueLabel}
    className="shrink-0 rounded-control px-1.5 py-0.5 text-caption font-medium hover:bg-fg/5 focus-visible:ring-2 focus-visible:ring-focus"
    onClick={() => setCurrentId(nextMessageAreaEntry(entries, now, visible.id)?.id ?? null)}>{t("messageArea.more", {count: queued})}</button> : null;
  return <div data-testid="workbook-message-area" data-tier={visible.tier} className="shrink-0 bg-surface"
    onMouseEnter={() => {hovered.current = true; setPaused();}} onMouseLeave={() => {hovered.current = false; setPaused();}}
    onFocus={() => {focused.current = focusInside.current = true; setPaused();}}
    onBlur={event => {
      if (event.currentTarget.contains(event.relatedTarget as Node | null)) return;
      if (event.relatedTarget) focusInside.current = false;
      focused.current = false; setPaused();
    }}>
    <MessageAreaSlotContext.Provider value={{queueControl, afterDismiss: () => {
      // The banner and its focused button are gone; leaving the area ends any focus pause.
      focused.current = focusInside.current = false; hovered.current = false; setPaused(); returnFocus?.();
    }}}>{visible.render()}</MessageAreaSlotContext.Provider>
  </div>;
}
