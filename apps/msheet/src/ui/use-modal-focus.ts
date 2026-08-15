import {
  useCallback,
  useEffect,
  useRef,
  type RefObject,
} from "react";
import {
  containTabFocus,
  focusMenuElement,
  getFocusableMenuElements,
} from "./menu-keyboard";

interface UseModalFocusArgs {
  containerRef: RefObject<HTMLElement | null>;
  initialFocusRef?: RefObject<HTMLElement | null>;
  onClose(): void;
  onInitialFocus?(): void;
  onReturnFocus?(): void;
}

interface UseModalFocusResult {
  closeAndRestoreFocus(): void;
}

function scheduleFocus(callback: () => void): number {
  return window.requestAnimationFrame
    ? window.requestAnimationFrame(callback)
    : window.setTimeout(callback, 0);
}

export function useModalFocus({
  containerRef,
  initialFocusRef,
  onClose,
  onInitialFocus,
  onReturnFocus,
}: UseModalFocusArgs): UseModalFocusResult {
  const initialFocusFrameRef = useRef<number | null>(null);
  const openerRef = useRef<HTMLElement | null>(null);
  const onCloseRef = useRef(onClose);
  const onInitialFocusRef = useRef(onInitialFocus);
  const onReturnFocusRef = useRef(onReturnFocus);

  onCloseRef.current = onClose;
  onInitialFocusRef.current = onInitialFocus;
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
      const container = containerRef.current;
      const initialFocus = initialFocusRef?.current
        ?? (container ? getFocusableMenuElements(container)[0] : undefined);
      if (focusMenuElement(initialFocus)) {
        onInitialFocusRef.current?.();
      }
    });

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        closeAndRestoreFocus();
        return;
      }

      const container = containerRef.current;
      if (!container) return;
      containTabFocus(event, getFocusableMenuElements(container));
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
  }, [closeAndRestoreFocus, containerRef, initialFocusRef]);

  return { closeAndRestoreFocus };
}
