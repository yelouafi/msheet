import {createContext, useCallback, useContext, useEffect, useRef, type RefObject} from "react";
import {containOwnedMenuTabFocus, focusMenuElement, getFocusableMenuElements, getOwnedMenuFocusableElements} from "../menu-keyboard";

/**
 * Focus mechanics for a modal dialog or an anchored popover (docs/ui-shell.md, "Behavior hooks").
 *
 * - On mount it remembers the focused element (the opener) and, on the next frame and only if it is then the topmost
 *   scope, focuses `initialFocusRef`, or the
 *   first focusable element (modal: inside `containerRef`; popover: inside the surfaces marked
 *   `data-menu-owned-by={ownerId}`), unless focus is already inside by then.
 * - Tab and Shift+Tab wrap inside the scope (in a modal a radio group is one stop, its checked or else first radio, as
 *   the browser tabs); Escape closes it. `close()` calls `onClose` and, unless that refused, on the
 *   next frame `onReturnFocus` or else refocuses the opener (looked up by id when it was re-rendered).
 * - Scopes form a stack. A scope rendered below a `FocusScopeDepth` provider holding another scope's `depth` (as
 *   ModalDialog provides around its content) is above that scope; among equals the later one is on top. Only the
 *   topmost scope handles keys, so Escape in a popover opened inside a modal closes only the popover. An Escape whose
 *   default was already prevented is left alone, and an inactive topmost scope (`active: false`, e.g. a modal
 *   collapsed while picking a range) stands down without letting the scopes below it act.
 */
export type FocusScopeOptions = {
  /** Return false to refuse the close: focus then stays where it is. */
  onClose(): void | false;
  onReturnFocus?(): void;
  /** While false the scope keeps its place in the stack but handles neither Escape nor Tab. Defaults to true. */
  active?: boolean;
} & ({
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
  /** Escape from inside an element matching this selector is left to that element. */
  escapeIgnoreSelector?: string;
});

export interface FocusScope {
  /** Closes the scope and returns focus to the opener (or `onReturnFocus`) on the next frame. */
  close(): void;
  /** This scope's nesting depth, to provide with `FocusScopeDepth` around its content. */
  depth: number;
}

/** The depth of the enclosing focus scope (0 outside any). */
export const FocusScopeDepth = createContext(0);

type Layer = {token: symbol; depth: number};
const stack: Layer[] = [];
const topmost = () => stack.reduce<Layer | undefined>((top, layer) => !top || layer.depth >= top.depth ? layer : top, undefined)?.token;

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

  const close = useCallback(() => {
    if (latest.current.onClose() === false) return;
    scheduleFocus(() => {
      const {onReturnFocus} = latest.current;
      if (onReturnFocus) {onReturnFocus(); return;}
      const opener = openerRef.current;
      const current = opener?.isConnected ? opener : opener?.id ? document.getElementById(opener.id) : null;
      current?.focus();
    });
  }, []);

  const {mode} = options;
  const ownerId = options.mode === "popover" ? options.ownerId : undefined;
  useEffect(() => {
    const token = Symbol(mode);
    stack.push({token, depth});
    openerRef.current = document.activeElement instanceof HTMLElement ? document.activeElement : null;
    let frame: number | null = null;
    frame = scheduleFocus(() => {
      frame = null;
      // A scope mounted together with one nested above it (a modal opening with its popover) leaves focus to that one.
      if (topmost() !== token) return;
      const current = latest.current;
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
        if (event.defaultPrevented) return;
        if (current.mode === "popover" && current.escapeIgnoreSelector && event.target instanceof Element
          && event.target.closest(current.escapeIgnoreSelector)) return;
        event.preventDefault();
        // A modal's Escape is its own: surfaces below it (the Find card's document listener) must not close as well.
        if (current.mode === "modal") event.stopPropagation();
        close();
        return;
      }
      if (current.mode === "modal") {
        const container = current.containerRef.current;
        if (!container || event.key !== "Tab") return;
        if (current.holdFocus) {event.preventDefault(); container.focus(); return;}
        containModalTabFocus(event, container);
      } else {
        containOwnedMenuTabFocus(event, current.ownerId);
      }
    };

    document.addEventListener("keydown", handleKeyDown, true);
    return () => {
      document.removeEventListener("keydown", handleKeyDown, true);
      const index = stack.findIndex(layer => layer.token === token);
      if (index >= 0) stack.splice(index, 1);
      if (frame !== null) {
        window.cancelAnimationFrame?.(frame);
        window.clearTimeout(frame);
      }
    };
  }, [close, depth, mode, ownerId]);

  return {close, depth};
}
