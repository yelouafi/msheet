import {
  useEffect,
  type Dispatch,
  type RefObject,
  type SetStateAction,
} from "react";

type DismissPointerEventName = "mousedown" | "pointerdown";

interface UseDismissibleLayerOptions<
  TRoot extends HTMLElement,
  TTrigger extends HTMLElement,
> {
  open: boolean;
  rootRef: RefObject<TRoot | null>;
  setOpen: Dispatch<SetStateAction<boolean>>;
  pointerEventName?: DismissPointerEventName;
  restoreFocusRef?: RefObject<TTrigger | null>;
}

export function useDismissibleLayer<
  TRoot extends HTMLElement,
  TTrigger extends HTMLElement = HTMLElement,
>({
  open,
  rootRef,
  setOpen,
  pointerEventName = "pointerdown",
  restoreFocusRef,
}: UseDismissibleLayerOptions<TRoot, TTrigger>) {
  useEffect(() => {
    if (!open) return undefined;

    const handlePointerDown = (event: MouseEvent | PointerEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      restoreFocusRef?.current?.focus();
    };

    document.addEventListener(pointerEventName, handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener(pointerEventName, handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open, pointerEventName, restoreFocusRef, rootRef, setOpen]);
}
