import {createContext, useContext, useEffect, useId, useLayoutEffect, useRef, useState, type CSSProperties, type ReactNode, type RefObject} from "react";
import {cx} from "./class-names";
import {placeAnchored, type AnchoredPlacement, type PlacementAlign, type PlacementSide} from "./placement";
import {InsideModal, useFocusScope} from "./use-focus-scope";

/** The owner id of the enclosing popover: surfaces it owns elsewhere in the DOM (a submenu) carry it as `data-menu-owned-by`. */
export const PopoverOwner = createContext<string | undefined>(undefined);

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
  /** Only for a popover that is a dialog (its content is not a Menu). */
  role?: "dialog";
  label?: string;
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
 */
export function Popover({open, anchorRef, onClose, onReturnFocus, side, align, keepMounted = false, role, label, testId, className, children}: PopoverProps) {
  const ownerId = useId(), surface = useRef<HTMLDivElement>(null), insideModal = useContext(InsideModal);
  const [placement, setPlacement] = useState<AnchoredPlacement | null>(null);
  if (!open && !keepMounted) return null;
  const style: CSSProperties = open && placement ? {left: placement.left, top: placement.top, maxHeight: placement.maxHeight} : {left: 0, top: 0, visibility: "hidden"};
  return <>
    <div ref={surface} hidden={!open} role={role} aria-label={label} data-testid={testId} data-menu-owned-by={ownerId}
      className={cx(surfaceClass, insideModal ? "z-(--layer-popover-modal)" : "z-(--layer-popover)", className)} style={style}
      onKeyDown={event => {if (event.defaultPrevented) event.stopPropagation();}}>
      <PopoverOwner.Provider value={ownerId}>{children}</PopoverOwner.Provider>
    </div>
    {/* A sibling after the surface, so the surface ref is attached when its layout effect measures. */}
    {open ? <PopoverBehavior ownerId={ownerId} surface={surface} anchorRef={anchorRef} side={side} align={align}
      onClose={onClose} onReturnFocus={onReturnFocus} onPlace={setPlacement} /> : null}
  </>;
}

/** Mounted only while open: the focus scope, outside-press dismissal and placement. */
function PopoverBehavior({ownerId, surface, anchorRef, side, align, onClose, onReturnFocus, onPlace}: {
  ownerId: string; surface: RefObject<HTMLDivElement | null>; anchorRef: RefObject<HTMLElement | null>; side?: PlacementSide; align?: PlacementAlign;
  onClose(): void; onReturnFocus?(): void; onPlace(placement: AnchoredPlacement | null): void;
}) {
  useFocusScope({mode: "popover", ownerId, onClose, escapeIgnoreSelector: `[${OWN_ESCAPE_ATTRIBUTE}]`,
    onReturnFocus: () => {if (onReturnFocus) onReturnFocus(); else anchorRef.current?.focus();}});
  useOutsidePointerDown(target => Boolean(surface.current?.contains(target) || anchorRef.current?.contains(target)
    || target.closest(`[data-menu-owned-by="${ownerId}"]`)), onClose);
  useLayoutEffect(() => {
    const measure = () => {
      const anchor = anchorRef.current, element = surface.current;
      if (!anchor || !element) return;
      // The natural height, before any maxHeight: scrollHeight plus the borders.
      const size = {width: element.offsetWidth, height: element.scrollHeight + element.offsetHeight - element.clientHeight};
      onPlace(placeAnchored({anchor: anchor.getBoundingClientRect(), size, viewport: {width: window.innerWidth, height: window.innerHeight}, side, align}));
    };
    measure();
    // Capture-phase scroll: an ancestor scrolling (the toolbar overflow) moves the anchor, so the popover follows it.
    window.addEventListener("resize", measure);
    window.addEventListener("scroll", measure, true);
    return () => {window.removeEventListener("resize", measure); window.removeEventListener("scroll", measure, true); onPlace(null);};
  }, [anchorRef, surface, side, align, onPlace]);
  return null;
}
