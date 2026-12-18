import {createContext, useCallback, useContext, useEffect, useRef, type RefObject} from "react";
import {containOwnedMenuTabFocus, focusMenuElement, getFocusableMenuElements, getOwnedMenuFocusableElements} from "../menu-keyboard";

/**
 * Focus mechanics for a modal dialog, an anchored popover or a floating card (docs/ui-shell.md, "Behavior hooks").
 *
 * - On mount it remembers the focused element (the opener) and, on the next frame and only if it is then the topmost
 *   scope, focuses `initialFocusRef`, or the
 *   first focusable element (modal: inside `containerRef`; popover: inside the surfaces marked
 *   `data-menu-owned-by={ownerId}`), unless focus is already inside by then. A card focuses itself when it opens.
 * - Tab and Shift+Tab wrap inside the scope (in a modal a radio group is one stop, its checked or else first radio, as
 *   the browser tabs); Escape closes it, except while an IME composes. A `card` (a floating, non-blocking card such as
 *   Find) contains no Tab and handles any Escape that reaches the document, after the page's own handlers, as a
 *   document listener would. `close()` calls `onClose` and, unless that refused, on the
 *   next frame `onReturnFocus` or else refocuses the opener (looked up by id when it was re-rendered).
 * - Scopes form a stack. A scope rendered below a `FocusScopeDepth` provider holding another scope's `depth` (as
 *   ModalDialog provides around its content) is above that scope. Among siblings a modal or popover is above a card
 *   (whenever they opened), and otherwise the later one is on top. Only the
 *   topmost scope handles keys, so Escape in a popover opened inside a modal closes only the popover. An Escape whose
 *   default was already prevented is left alone, and an inactive topmost scope (`active: false`, e.g. a modal
 *   collapsed while picking a range) stands down without letting the scopes below it act. Handlers outside the hook
 *   that serve a scope (a range picker inside a modal) check its `isTopmost()`.
 * - With `returnFocusOnUnmount`, a scope removed without `close()` (its host closed it) also returns focus, on the
 *   next frame, as `close()` would.
 */
export type FocusScopeOptions = {
  /** Return false to refuse the close: focus then stays where it is. */
  onClose(): void | false;
  onReturnFocus?(): void;
  /** While false the scope keeps its place in the stack but handles neither Escape nor Tab. Defaults to true. */
  active?: boolean;
  /** Also return focus when the host removes the scope without `close()` (e.g. a session switch). */
  returnFocusOnUnmount?: boolean;
  /** Escape from inside an element matching this selector is left to that element (modal and popover). */
  escapeIgnoreSelector?: string;
} & ({
  mode: "card";
} | {
  mode: "modal";
  containerRef: RefObject<HTMLElement | null>;
  initialFocusRef?: RefObject<HTMLElement | null>;
  /** Runs after the initial focus moved (for example to select an input's text). */
  onInitialFocus?(): void;
  /** While true Tab keeps focus on the container itself (a dialog whose controls are disabled while it commits). */
  holdFocus?: boolean;
} | {
  mode: "popover";
  ownerId: string;
});

export interface FocusScope {
  /** Closes the scope and returns focus to the opener (or `onReturnFocus`) on the next frame. */
  close(): void;
  /** This scope's nesting depth, to provide with `FocusScopeDepth` around its content. */
  depth: number;
  /** Whether this scope is the topmost open one, the one that handles keys. */
  isTopmost(): boolean;
}


/** The depth of the enclosing focus scope (0 outside any). */
export const FocusScopeDepth = createContext(0);
/** True inside a ModalDialog, so a popover opened there layers above the modal (`--layer-popover-modal`). */
export const InsideModal = createContext(false);

/** `rank` orders siblings at one depth: a floating card (0) stays below modals and popovers (1). */
type Layer = {token: symbol; depth: number; rank: number};
const stack: Layer[] = [];
const above = (layer: Layer, top: Layer) => layer.depth !== top.depth ? layer.depth > top.depth : layer.rank >= top.rank;
const topmost = () => stack.reduce<Layer | undefined>((top, layer) => !top || above(layer, top) ? layer : top, undefined)?.token;

function scheduleFocus(callback: () => void): number {
  return window.requestAnimationFrame ? window.requestAnimationFrame(callback) : window.setTimeout(callback, 0);
}

const radioGroup = (element: Element | null) => element instanceof HTMLInputElement && element.type === "radio" && element.name ? element.name : undefined;

/** Focusable controls of a modal, without those disabled through a disabled `<fieldset>`. */
const modalFocusable = (container: HTMLElement) => getFocusableMenuElements(container).filter(element => !element.matches(":disabled"));

/** Wraps Tab at the ends of a modal, treating each radio group as one tab stop. */
function containModalTabFocus(event: KeyboardEvent, container: HTMLElement) {
  const focusable = modalFocusable(container);
  const stops = focusable.filter(element => {
    const group = radioGroup(element);
    if (!group) return true;
    const radios = focusable.filter(other => radioGroup(other) === group) as HTMLInputElement[];
    return element === (radios.find(radio => radio.checked) ?? radios[0]);
  });
  if (stops.length === 0) return;
  const active = document.activeElement, activeGroup = radioGroup(active);
  const index = stops.findIndex(stop => stop === active || activeGroup !== undefined && radioGroup(stop) === activeGroup);
  if (index !== -1 && !(event.shiftKey ? index === 0 : index === stops.length - 1)) return;
  event.preventDefault();
  focusMenuElement(event.shiftKey ? stops[stops.length - 1] : stops[0]);
}

export function useFocusScope(options: FocusScopeOptions): FocusScope {
  const latest = useRef(options);
  latest.current = options;
  const openerRef = useRef<HTMLElement | null>(null);
  const depth = useContext(FocusScopeDepth) + 1;

  const tokenRef = useRef<symbol | null>(null), closedRef = useRef(false), mountedRef = useRef(false);
  const returnFocus = useCallback(() => {
    const {onReturnFocus} = latest.current;
    if (onReturnFocus) {onReturnFocus(); return;}
    const opener = openerRef.current;
    const current = opener?.isConnected ? opener : opener?.id ? document.getElementById(opener.id) : null;
    current?.focus();
  }, []);
  const close = useCallback(() => {
    if (latest.current.onClose() === false) return;
    closedRef.current = true;
    scheduleFocus(returnFocus);
  }, [returnFocus]);
  const isTopmost = useCallback(() => tokenRef.current !== null && topmost() === tokenRef.current, []);

  const {mode} = options;
  const ownerId = options.mode === "popover" ? options.ownerId : undefined;
  useEffect(() => {
    const token = Symbol(mode);
    stack.push({token, depth, rank: mode === "card" ? 0 : 1});
    tokenRef.current = token; mountedRef.current = true;
    openerRef.current = document.activeElement instanceof HTMLElement ? document.activeElement : null;
    let frame: number | null = null;
    frame = scheduleFocus(() => {
      frame = null;
      // A scope mounted together with one nested above it (a modal opening with its popover) leaves focus to that one.
      if (topmost() !== token) return;
      const current = latest.current;
      if (current.mode === "card") return;
      if (current.mode === "modal") {
        const container = current.containerRef.current;
        // Focus already moved inside (by the dialog itself or the user) before this frame stays where it is.
        if (container?.contains(document.activeElement) && document.activeElement !== container) return;
        const initial = current.initialFocusRef?.current ?? (container ? modalFocusable(container)[0] : undefined);
        if (focusMenuElement(initial)) current.onInitialFocus?.();
      } else {
        const active = document.activeElement instanceof HTMLElement ? document.activeElement : null;
        if (!active?.closest(`[data-menu-owned-by="${current.ownerId}"]`)) focusMenuElement(getOwnedMenuFocusableElements(current.ownerId)[0]);
      }
    });

    const handleKeyDown = (event: KeyboardEvent) => {
      if (topmost() !== token) return;
      const current = latest.current;
      if (current.active === false) return;
      if (event.key === "Escape") {
        if (event.isComposing || event.keyCode === 229) return;
        // A card closes on any Escape that reaches the document, as the Find card always has.
        if (event.defaultPrevented && current.mode !== "card") return;
        if (current.mode !== "card" && current.escapeIgnoreSelector && event.target instanceof Element
          && event.target.closest(current.escapeIgnoreSelector)) return;
        event.preventDefault();
        // A modal's Escape is its own: surfaces below it (the Find card's document listener) must not close as well.
        if (current.mode === "modal") event.stopPropagation();
        close();
        return;
      }
      if (current.mode === "popover") {containOwnedMenuTabFocus(event, current.ownerId); return;}
      if (current.mode === "card") return;
      const container = current.containerRef.current;
      if (!container || event.key !== "Tab") return;
      if (current.holdFocus) {event.preventDefault(); container.focus(); return;}
      containModalTabFocus(event, container);
    };

    const capture = mode !== "card";
    document.addEventListener("keydown", handleKeyDown, capture);
    return () => {
      document.removeEventListener("keydown", handleKeyDown, capture);
      const index = stack.findIndex(layer => layer.token === token);
      if (index >= 0) stack.splice(index, 1);
      if (tokenRef.current === token) tokenRef.current = null;
      mountedRef.current = false;
      if (frame !== null) {
        window.cancelAnimationFrame?.(frame);
        window.clearTimeout(frame);
      }
      // A development StrictMode re-run mounts the scope again before this frame, so it returns nothing.
      if (latest.current.returnFocusOnUnmount && !closedRef.current) scheduleFocus(() => {if (!mountedRef.current) returnFocus();});
    };
  }, [close, depth, mode, ownerId, returnFocus]);

  return {close, depth, isTopmost};
}
