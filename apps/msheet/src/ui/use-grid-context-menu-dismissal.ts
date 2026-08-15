import { useEffect, type RefObject } from "react";

interface UseGridContextMenuDismissalOptions {
  onClose: () => void;
  rootRef: RefObject<HTMLDivElement | null>;
}

export function useGridContextMenuDismissal({
  onClose,
  rootRef,
}: UseGridContextMenuDismissalOptions) {
  useEffect(() => {
    if (typeof document === "undefined" || typeof window === "undefined") return;

    const handlePointerDown = (event: PointerEvent) => {
      if (rootRef.current?.contains(event.target as Node)) return;
      onClose();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    const handleWindowChange = () => onClose();

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    window.addEventListener("blur", handleWindowChange);
    window.addEventListener("resize", handleWindowChange);
    window.addEventListener("scroll", handleWindowChange, true);

    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
      window.removeEventListener("blur", handleWindowChange);
      window.removeEventListener("resize", handleWindowChange);
      window.removeEventListener("scroll", handleWindowChange, true);
    };
  }, [onClose, rootRef]);
}
