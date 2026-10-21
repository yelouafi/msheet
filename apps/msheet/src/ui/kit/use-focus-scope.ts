import {createContext, useCallback, useContext, useEffect, useRef, type RefObject} from "react";
import {containOwnedMenuTabFocus, containTabFocus, focusMenuElement, getFocusableMenuElements, getOwnedMenuFocusableElements} from "../menu-keyboard";

/**
 * Focus mechanics for a modal dialog or an anchored popover (docs/ui-shell.md, "Behavior hooks").
 *
 * - On mount it remembers the focused element (the opener) and, on the next frame and only if it is then the topmost
 *   scope, focuses `initialFocusRef`, or the
 *   first focusable element (modal: inside `containerRef`; popover: inside the surfaces marked
 *   `data-menu-owned-by={ownerId}`, unless focus is already there).
 * - Tab and Shift+Tab wrap inside the scope; Escape closes it. `close()` calls `onClose` and, unless that refused, on the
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
        const initial = current.initialFocusRef?.current ?? (container ? getFocusableMenuElements(container)[0] : undefined);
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
        close();
        return;
      }
      if (current.mode === "modal") {
        const container = current.containerRef.current;
        if (container) containTabFocus(event, getFocusableMenuElements(container));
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
