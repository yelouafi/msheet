import {
  useCallback,
  useEffect,
  useRef,
} from "react";
import {
  containOwnedMenuTabFocus,
  focusMenuElement,
  getOwnedMenuFocusableElements,
} from "./menu-keyboard";

interface UsePopoverFocusArgs {
  escapeIgnoreSelector?: string;
  onClose(): void;
  onReturnFocus?(): void;
  ownerId: string;
}

interface UsePopoverFocusResult {
  closeAndRestoreFocus(): void;
}

function scheduleFocus(callback: () => void): number {
  return window.requestAnimationFrame
    ? window.requestAnimationFrame(callback)
    : window.setTimeout(callback, 0);
}

export function usePopoverFocus({
  escapeIgnoreSelector,
  onClose,
  onReturnFocus,
  ownerId,
}: UsePopoverFocusArgs): UsePopoverFocusResult {
  const initialFocusFrameRef = useRef<number | null>(null);
  const openerRef = useRef<HTMLElement | null>(null);
  const onCloseRef = useRef(onClose);
  const onReturnFocusRef = useRef(onReturnFocus);

  onCloseRef.current = onClose;
  onReturnFocusRef.current = onReturnFocus;

  const closeAndRestoreFocus = useCallback(() => {
    onCloseRef.current();
    scheduleFocus(() => {
      if (onReturnFocusRef.current) {
        onReturnFocusRef.current();
        return;
      }

      const opener = openerRef.current;
      const currentOpener = opener?.isConnected
        ? opener
        : opener?.id
          ? document.getElementById(opener.id)
          : null;
      currentOpener?.focus();
    });
  }, []);

  useEffect(() => {
    openerRef.current = document.activeElement instanceof HTMLElement
      ? document.activeElement
      : null;
    initialFocusFrameRef.current = scheduleFocus(() => {
      initialFocusFrameRef.current = null;
      const activeElement = document.activeElement instanceof HTMLElement
        ? document.activeElement
        : null;
      if (activeElement?.closest(`[data-menu-owned-by="${ownerId}"]`)) {
        return;
      }
      focusMenuElement(getOwnedMenuFocusableElements(ownerId)[0]);
    });

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        const target = event.target instanceof HTMLElement ? event.target : null;
        if (escapeIgnoreSelector && target?.closest(escapeIgnoreSelector)) {
          return;
        }
        event.preventDefault();
        closeAndRestoreFocus();
        return;
      }
      containOwnedMenuTabFocus(event, ownerId);
    };

    document.addEventListener("keydown", handleKeyDown, true);
    return () => {
      document.removeEventListener("keydown", handleKeyDown, true);
      if (initialFocusFrameRef.current !== null) {
        window.cancelAnimationFrame?.(initialFocusFrameRef.current);
        window.clearTimeout(initialFocusFrameRef.current);
        initialFocusFrameRef.current = null;
      }
    };
  }, [closeAndRestoreFocus, escapeIgnoreSelector, ownerId]);

  return { closeAndRestoreFocus };
}
