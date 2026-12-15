import {createContext, useContext, useEffect, useId, useLayoutEffect, useRef, useState, type CSSProperties, type ReactNode, type RefObject} from "react";
import {cx} from "./class-names";
import {placeAnchored, type AnchoredPlacement, type PlacementAlign, type PlacementSide} from "./placement";
import {useAnchorTracking} from "./use-anchor-tracking";
import {InsideModal, useFocusScope} from "./use-focus-scope";

/** The owner id of the enclosing popover: surfaces it owns elsewhere in the DOM (a submenu) carry it as `data-menu-owned-by`. */
export const PopoverOwner = createContext<string | undefined>(undefined);

/**
 * Open popups (kit menus, popover dialogs and modal dialogs): keys and presses inside them are theirs, so toolbar
 * roving focus, the toolbar overflow and grid wheel handling leave them alone.
 */
export const POPUP_SURFACE_SELECTOR = '[role="menu"], [role="dialog"]';

/** Marks a surface that handles its own Escape (a submenu), so the popover around it leaves that Escape alone. */
export const OWN_ESCAPE_ATTRIBUTE = "data-own-escape";

/**
 * Calls `onOutside` on a pointer press outside `inside(target)` while mounted. It listens in the capture phase, so a
 * handler that stops propagation inside the page cannot hide the press.
 */
export function useOutsidePointerDown(inside: (target: Element) => boolean, onOutside: () => void) {
  const latest = useRef({inside, onOutside});
  latest.current = {inside, onOutside};
  useEffect(() => {
    const handle = (event: PointerEvent) => {
      const target = event.target instanceof Element ? event.target : null;
      if (!target || !latest.current.inside(target)) latest.current.onOutside();
    };
    document.addEventListener("pointerdown", handle, true);
    return () => document.removeEventListener("pointerdown", handle, true);
  }, []);
}

export interface PopoverProps {
  open: boolean;
  /** The control the popover is anchored to. Pressing it is not an outside press (it toggles the popover itself). */
  anchorRef: RefObject<HTMLElement | null>;
  /** Escape or a pointer press outside: the host closes the popover. */
  onClose(): void;
  /** Replaces focusing the anchor after Escape (e.g. a control that returns focus to the sheet). */
  onReturnFocus?(): void;
  side?: PlacementSide;
  align?: PlacementAlign;
  /** Keep the content in the DOM, hidden, while closed (its state and checked items stay queryable). */
  keepMounted?: boolean;
  /** A popover whose content is a form rather than a Menu: while open, the surface has the dialog role, named by `label`. */
  dialog?: boolean;
  label?: string;
  /** Size the surface to the anchor's width (a dropdown under its field). */
  matchAnchorWidth?: boolean;
  /** Caps the surface height in px (it scrolls past it), below the room the viewport leaves. One scroll container: content must not scroll itself. */
  maxHeight?: number;
  /** Also close on a wheel or scroll outside the surface (a grid header popover that does not follow grid scrolling). */
  dismissOnOutsideScroll?: boolean;
  /** While the content commits: `aria-busy` on the surface. */
  busy?: boolean;
  testId?: string;
  /** Layout only (width). */
  className?: string;
  children: ReactNode;
}

const surfaceClass = "fixed overflow-auto rounded-popover border border-border bg-surface text-fg shadow-popover outline-none";

/**
 * An anchored popover (docs/ui-shell.md, "Kit"): placed by `placeAnchored` below (or flipped above) its anchor, at
 * `--layer-popover`, or `--layer-popover-modal` inside a ModalDialog. It renders in place, so inside a modal it is part
 * of the modal's DOM; it is a popover focus scope (Tab stays inside, Escape closes only the topmost surface and returns
 * focus to the anchor or `onReturnFocus`) and closes on a pointer press outside it, without moving focus. It stops the
 * propagation of keys it or its content handled (default prevented), so grid and toolbar handlers do not act on them.
 * It follows its anchor: it is placed again after each render of its host, on window resize and on an ancestor's
 * scroll (scrolls inside the surface are ignored).
 */
export function Popover({open, anchorRef, onClose, onReturnFocus, side, align, keepMounted = false, dialog = false, label, matchAnchorWidth = false, maxHeight,
  dismissOnOutsideScroll = false, busy, testId, className, children}: PopoverProps) {
  const ownerId = useId(), surface = useRef<HTMLDivElement>(null), insideModal = useContext(InsideModal);
  const [placement, setPlacement] = useState<Placed | null>(null);
  if (!open && !keepMounted) return null;
  const style: CSSProperties = open && placement ? {left: placement.left, top: placement.top, maxHeight: placement.maxHeight, width: placement.width}
    // Before its first placement the surface is transparent rather than `visibility: hidden`, so a host can focus its
    // content as it opens (focus fails inside a visibility-hidden subtree).
    : {left: 0, top: 0, opacity: 0, pointerEvents: "none"};
  return <>
    <div ref={surface} hidden={!open} role={dialog && open ? "dialog" : undefined} aria-label={label} aria-busy={busy} data-popover="" data-testid={testId} data-menu-owned-by={ownerId}
      className={cx(surfaceClass, insideModal ? "z-(--layer-popover-modal)" : "z-(--layer-popover)", className)} style={style}
      onKeyDown={event => {if (event.defaultPrevented) event.stopPropagation();}}>
      <PopoverOwner.Provider value={ownerId}>{children}</PopoverOwner.Provider>
    </div>
    {/* A sibling after the surface, so the surface ref is attached when its layout effect measures. */}
    {open ? <PopoverBehavior ownerId={ownerId} surface={surface} anchorRef={anchorRef} side={side} align={align} matchAnchorWidth={matchAnchorWidth} maxHeight={maxHeight}
      dismissOnOutsideScroll={dismissOnOutsideScroll} onClose={onClose} onReturnFocus={onReturnFocus} onPlace={setPlacement} /> : null}
  </>;
}

type Placed = AnchoredPlacement & {width?: number};

/** Mounted only while open: the focus scope, outside-press dismissal and placement. */
function PopoverBehavior({ownerId, surface, anchorRef, side, align, matchAnchorWidth, maxHeight = Infinity, dismissOnOutsideScroll, onClose, onReturnFocus, onPlace}: {
  ownerId: string; surface: RefObject<HTMLDivElement | null>; anchorRef: RefObject<HTMLElement | null>; side?: PlacementSide; align?: PlacementAlign;
  matchAnchorWidth: boolean; maxHeight?: number; dismissOnOutsideScroll: boolean; onClose(): void; onReturnFocus?(): void; onPlace(placement: Placed | null): void;
}) {
  useFocusScope({mode: "popover", ownerId, onClose, escapeIgnoreSelector: `[${OWN_ESCAPE_ATTRIBUTE}]`,
    onReturnFocus: () => {if (onReturnFocus) onReturnFocus(); else anchorRef.current?.focus();}});
  useOutsidePointerDown(target => Boolean(surface.current?.contains(target) || anchorRef.current?.contains(target)
    || target.closest(`[data-menu-owned-by="${ownerId}"]`)), onClose);
  const placed = useRef<Placed | null>(null);
  const measure = () => {
    const anchor = anchorRef.current, element = surface.current;
    if (!anchor || !element) return;
    const rect = anchor.getBoundingClientRect(), width = matchAnchorWidth ? rect.width : undefined;
    // The natural height, before any maxHeight: scrollHeight plus the borders.
    const size = {width: width ?? element.offsetWidth, height: Math.min(maxHeight, element.scrollHeight + element.offsetHeight - element.clientHeight)};
    const anchored = placeAnchored({anchor: rect, size, viewport: {width: window.innerWidth, height: window.innerHeight}, side, align});
    const next: Placed = {...anchored, maxHeight: Math.min(anchored.maxHeight, maxHeight), width}, previous = placed.current;
    if (previous && previous.left === next.left && previous.top === next.top && previous.maxHeight === next.maxHeight
      && previous.width === next.width && previous.side === next.side) return;
    placed.current = next;
    onPlace(next);
  };
  // After every render: the host re-renders when its anchor moves (a grid header button placed from a renderer view
  // model) or its content changes size. An unchanged placement is not published again.
  useLayoutEffect(measure);
  // Window resizes, an ancestor's scroll (the toolbar overflow) and anchor resizes move the anchor as well.
  useAnchorTracking(measure, {anchorRef, ignoreScrollInside: surface});
  useLayoutEffect(() => () => {placed.current = null; onPlace(null);}, [onPlace]);
  const latestClose = useRef(onClose);
  latestClose.current = onClose;
  useEffect(() => {
    if (!dismissOnOutsideScroll) return undefined;
    const dismiss = (event: Event) => {if (!(event.target instanceof Node && surface.current?.contains(event.target))) latestClose.current();};
    for (const type of ["wheel", "scroll"]) document.addEventListener(type, dismiss, true);
    return () => {for (const type of ["wheel", "scroll"]) document.removeEventListener(type, dismiss, true);};
  }, [dismissOnOutsideScroll, surface]);
  return null;
}
